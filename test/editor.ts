import { expect } from 'chai';
import type { Dropdown } from '../src/utils/dropdown';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

type DropdownElement = HTMLElement & { dropdown: Dropdown };

function rows(count: number) {
    const data: string[][] = [];
    for (let j = 0; j < count; j++) {
        data.push([`${j}`, '']);
    }
    return data;
}

describe('Editor', () => {
    it('keeps the text editor open when the grid scrolls', () => {
        const instance = jspreadsheet(root, {
            worksheets: [{ data: rows(300), lazyLoading: true, tableOverflow: true }],
        });

        const worksheet = instance[0];
        worksheet.openEditor(worksheet.records[1][0].element);
        worksheet.content.dispatchEvent(new window.Event('scroll'));

        expect(worksheet.editor.cell).to.not.equal(null);
    });

    it('closes a dropdown editor when the grid scrolls', () => {
        const instance = jspreadsheet(root, {
            worksheets: [
                {
                    data: rows(300),
                    columns: [{ type: 'dropdown', source: ['0', '1', '2'] }, {}],
                    lazyLoading: true,
                    tableOverflow: true,
                },
            ],
        });

        const worksheet = instance[0];
        worksheet.openEditor(worksheet.records[1][0].element);
        worksheet.content.dispatchEvent(new window.Event('scroll'));

        expect(worksheet.editor.cell).to.equal(null);
    });

    it('opens a multiple dropdown editor when the value is a number', () => {
        const instance = jspreadsheet(root, {
            worksheets: [
                {
                    data: [[1], ['1;2']],
                    columns: [
                        {
                            type: 'dropdown',
                            multiple: true,
                            source: [
                                { id: 1, name: 'One' },
                                { id: 2, name: 'Two' },
                            ],
                        },
                    ],
                },
            ],
        });

        const worksheet = instance[0];
        const cell = worksheet.getCell('A1');
        worksheet.openEditor(cell);

        expect(worksheet.editor.cell).to.not.equal(null);
        // The element of the editor holds its dropdown
        expect((cell.children[0] as HTMLElement & { dropdown: Dropdown }).dropdown.getValue(true)).to.deep.equal(['1']);

        worksheet.closeEditor(cell, true);
        expect(worksheet.editor.cell).to.equal(null);
        expect(`${worksheet.getValueFromCoords(0, 0)}`).to.equal('1');
    });

    it('saves and closes the text editor when lazy loading removes its row', async () => {
        // The grid loads rows 100 ms after a scroll, one load at a time. Let the loads of the tests before end.
        await new Promise((resolve) => setTimeout(resolve, 150));

        const instance = jspreadsheet(root, {
            worksheets: [{ data: rows(300), lazyLoading: true, tableOverflow: true }],
        });

        const worksheet = instance[0];
        worksheet.openEditor(worksheet.records[0][1].element);
        worksheet.records[0][1].element.querySelector<HTMLInputElement | HTMLTextAreaElement>('input, textarea')!.value = 'typed';

        worksheet.content.dispatchEvent(new window.WheelEvent('wheel', { deltaY: 100 }));
        await new Promise((resolve) => setTimeout(resolve, 150));

        expect(worksheet.tbody.contains(worksheet.records[0][1].element)).to.equal(false);
        expect(worksheet.editor.cell).to.equal(null);
        expect(worksheet.getValueFromCoords(1, 0)).to.equal('typed');
    });
    describe('oneditordetach', () => {
        // The wheel loads rows 100 ms after the event, and the load removes the first rows, also the row of the editor
        async function detachByScroll(options: Partial<Jspreadsheet.SpreadsheetOptions>, ignoreEvents = false) {
            // The grid loads one page at a time. Let the loads of the tests before end.
            await new Promise((resolve) => setTimeout(resolve, 150));
            const worksheet = jspreadsheet(root, { worksheets: [{ data: rows(300), lazyLoading: true, tableOverflow: true }], ...options })[0];
            worksheet.openEditor(worksheet.records[0][1].element);
            worksheet.records[0][1].element.querySelector<HTMLInputElement | HTMLTextAreaElement>('input, textarea')!.value = 'typed';
            worksheet.parent.ignoreEvents = ignoreEvents;
            try {
                worksheet.content.dispatchEvent(new window.WheelEvent('wheel', { deltaY: 100 }));
                await new Promise((resolve) => setTimeout(resolve, 150));
            } finally {
                worksheet.parent.ignoreEvents = false;
            }
            return worksheet;
        }

        it('closes the editor without a save when the handler takes the edit', async () => {
            const calls: [number, number, string][] = [];
            const worksheet = await detachByScroll({
                oneditordetach: (instance, td, x, y) => {
                    calls.push([x, y, (td.children[0] as HTMLInputElement).value]);
                    return true;
                },
            });

            expect(calls).to.eql([[1, 0, 'typed']]);
            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(worksheet.getValueFromCoords(1, 0)).to.not.equal('typed');
        });

        it('saves the editor when the handler does not take the edit', async () => {
            let calls = 0;
            const worksheet = await detachByScroll({
                oneditordetach: () => {
                    calls++;
                    return undefined;
                },
            });

            expect(calls).to.equal(1);
            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(worksheet.getValueFromCoords(1, 0)).to.equal('typed');
        });

        it('does nothing more when the handler closed the editor itself', async () => {
            const ends: boolean[] = [];
            const worksheet = await detachByScroll({
                oneditordetach: (instance, td) => {
                    instance.closeEditor(td, true);
                    return undefined;
                },
                oneditionend: (instance, td, x, y, value, saved) => {
                    ends.push(saved);
                },
            });

            expect(ends).to.eql([true]);
            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(worksheet.getValueFromCoords(1, 0)).to.equal('typed');
        });

        it('does not save the edit when the handler moves the focus and takes the edit', async () => {
            const other = document.body.appendChild(document.createElement('input'));
            try {
                const worksheet = await detachByScroll({
                    oneditordetach: () => {
                        other.focus();
                        return true;
                    },
                });

                expect(document.activeElement).to.equal(other);
                expect(worksheet.getValueFromCoords(1, 0)).to.not.equal('typed');
            } finally {
                other.remove();
            }
        });

        it('gives the position of the cell after an insert above the editor', async () => {
            const calls: [number, number][] = [];
            await new Promise((resolve) => setTimeout(resolve, 150));
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: rows(300), lazyLoading: true, tableOverflow: true }],
                oneditordetach: (instance, td, x, y) => {
                    calls.push([x, y]);
                    return true;
                },
            })[0];
            worksheet.openEditor(worksheet.records[2][1].element);

            worksheet.insertRow(3, 0, true);
            worksheet.content.dispatchEvent(new window.WheelEvent('wheel', { deltaY: 100 }));
            await new Promise((resolve) => setTimeout(resolve, 150));

            expect(calls).to.eql([[1, 5]]);
        });

        it('occurs when a move of the selection loads another page', () => {
            const calls: [number, number][] = [];
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: rows(300), lazyLoading: true, tableOverflow: true }],
                oneditordetach: (instance, td, x, y) => {
                    calls.push([x, y]);
                    return true;
                },
            })[0];
            worksheet.updateSelectionFromCoords(1, 0, 1, 0);
            worksheet.openEditor(worksheet.records[0][1].element);

            worksheet.last(false, true);

            expect(calls).to.eql([[1, 0]]);
            expect(worksheet.editor.isOpen()).to.equal(false);
        });

        it('occurs while ignoreEvents is set', async () => {
            let calls = 0;
            const worksheet = await detachByScroll(
                {
                    oneditordetach: () => {
                        calls++;
                        return true;
                    },
                },
                true
            );

            expect(calls).to.equal(1);
            expect(worksheet.getValueFromCoords(1, 0)).to.not.equal('typed');
        });

        it('saves the edit with oneditionend and the change events while ignoreEvents is set, and sets it again', () => {
            const events: [string, boolean][] = [];
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: [['a', 'b']] }],
                oneditordetach: (instance) => {
                    events.push(['oneditordetach', instance.parent.ignoreEvents === true]);
                    return undefined;
                },
                oneditionend: (instance) => {
                    events.push(['oneditionend', instance.parent.ignoreEvents === true]);
                },
                onchange: (instance) => {
                    events.push(['onchange', instance.parent.ignoreEvents === true]);
                },
            })[0];
            worksheet.openEditor(worksheet.getCell('B1') as HTMLTableCellElement);
            (worksheet.editor.cell!.children[0] as HTMLTextAreaElement).value = 'typed';

            worksheet.parent.ignoreEvents = true;
            try {
                worksheet.editor.detach();
                expect(worksheet.parent.ignoreEvents).to.equal(true);
            } finally {
                worksheet.parent.ignoreEvents = false;
            }

            expect(events).to.eql([
                ['oneditordetach', false],
                ['onchange', false],
                ['oneditionend', false],
            ]);
            expect(worksheet.getValueFromCoords(1, 0)).to.equal('typed');
        });
    });

    describe('an undo that takes the row of the editor out of the table', () => {
        const names = ['a', 'b', 'c', 'd', 'e'];

        // A page has 3 rows. The editor is open in the last row of the first page.
        function typeInLastRow(worksheet: Jspreadsheet.WorksheetInstance) {
            worksheet.openEditor(worksheet.getCell('A3') as HTMLTableCellElement);
            (worksheet.editor.cell!.children[0] as HTMLTextAreaElement).value = 'typed';
        }

        function load(options: Partial<Jspreadsheet.SpreadsheetOptions> = {}) {
            return jspreadsheet(root, { worksheets: [{ data: names.map((name) => [name]), pagination: 3 }], ...options })[0];
        }

        const column = (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.getData().map((row) => row[0]);

        it('gives the typed text its own undo step', () => {
            const worksheet = load();
            worksheet.deleteRow(0, 1);
            typeInLastRow(worksheet);

            worksheet.undo();
            expect(column(worksheet)).to.eql(['a', 'b', 'c', 'typed', 'e']);
            expect(worksheet.editor.isOpen()).to.equal(false);

            worksheet.undo();
            expect(column(worksheet)).to.eql(names);
            expect(worksheet.history.canUndo()).to.equal(false);

            worksheet.redo();
            expect(column(worksheet)).to.eql(['a', 'b', 'c', 'typed', 'e']);
            expect(worksheet.history.canRedo()).to.equal(false);
        });

        it('gives the typed text its own undo step after a redo', () => {
            const worksheet = load();
            worksheet.insertRow(1, 0, true);
            worksheet.undo();
            typeInLastRow(worksheet);

            worksheet.redo();
            expect(column(worksheet)).to.eql(['', 'a', 'b', 'typed', 'd', 'e']);

            worksheet.undo();
            expect(column(worksheet)).to.eql(['', 'a', 'b', 'c', 'd', 'e']);
            worksheet.undo();
            expect(column(worksheet)).to.eql(names);
        });

        it('gives the typed text its own undo step after shiftRows', () => {
            const worksheet = load();
            worksheet.setValue('A1', 'first');
            typeInLastRow(worksheet);

            worksheet.shiftRows(0, 1, true);
            expect(column(worksheet)).to.eql(['', 'first', 'b', 'typed', 'd', 'e']);

            worksheet.undo();
            expect(column(worksheet)).to.eql(['', 'first', 'b', 'c', 'd', 'e']);
            worksheet.undo();
            expect(column(worksheet)).to.eql(['', 'a', 'b', 'c', 'd', 'e']);
            expect(worksheet.history.canUndo()).to.equal(false);
        });

        it('gives the typed text its own undo step after shiftColumns', () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: names.map((name, y) => [y % 2 ? 'odd' : 'even', name]),
                        columns: [{}, {}],
                        filters: true,
                        pagination: 2,
                    },
                ],
            })[0];
            // The filter shows the rows a, c and e, and the first page has a and c
            worksheet.openFilter(0);
            const dropdown = worksheet.filter!.querySelector<DropdownElement>('.jdropdown')!.dropdown;
            dropdown.setValue('even');
            dropdown.close();
            worksheet.openEditor(worksheet.getCell('B3') as HTMLTableCellElement);
            (worksheet.editor.cell!.children[0] as HTMLTextAreaElement).value = 'typed';

            // Without the column, its filter goes, and the first page has a and b
            worksheet.shiftColumns(0, 1, false);
            expect(column(worksheet)).to.eql(['a', 'b', 'typed', 'd', 'e']);

            worksheet.undo();
            expect(column(worksheet)).to.eql(names);
            expect(worksheet.history.canUndo()).to.equal(false);
        });

        it('keeps the redo steps when the text did not change', () => {
            const worksheet = load();
            worksheet.deleteRow(0, 1);
            worksheet.openEditor(worksheet.getCell('A3') as HTMLTableCellElement);

            worksheet.undo();

            expect(column(worksheet)).to.eql(names);
            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(worksheet.history.canUndo()).to.equal(false);
            expect(worksheet.history.canRedo()).to.equal(true);
        });

        it('keeps the redo steps when the application takes the edit', () => {
            const worksheet = load({ oneditordetach: () => true });
            worksheet.deleteRow(0, 1);
            typeInLastRow(worksheet);

            worksheet.undo();

            expect(column(worksheet)).to.eql(names);
            expect(worksheet.history.canUndo()).to.equal(false);
            expect(worksheet.history.canRedo()).to.equal(true);
        });

        // A search shows the first page again before the rows change, so the row of the editor leaves before it gets its new place
        describe('with a search', () => {
            const data = () => ['x1', 'a2', 'a3', 'a4', 'x5', 'a6', 'a7'].map((name, y) => [name, `b${y + 1}`]);
            const actions: [string, (worksheet: Jspreadsheet.WorksheetInstance) => void, string, (worksheet: Jspreadsheet.WorksheetInstance) => void][] = [
                ['shiftRows with an insert', () => undefined, 'x5', (worksheet) => worksheet.shiftRows(0, 1, true)],
                ['shiftRows with a delete', () => undefined, 'x5', (worksheet) => worksheet.shiftRows(1, 1, false)],
                ['the undo of deleteRow', (worksheet) => worksheet.deleteRow(1, 1), 'x5', (worksheet) => worksheet.undo()],
                ['the undo of insertRow', (worksheet) => worksheet.insertRow(1, 0, true), 'x5', (worksheet) => worksheet.undo()],
                [
                    'the redo of insertRow',
                    (worksheet) => {
                        worksheet.insertRow(1, 0, true);
                        worksheet.undo();
                    },
                    'x5',
                    (worksheet) => worksheet.redo(),
                ],
                ['the undo of moveRow', (worksheet) => worksheet.moveRow(0, 6), 'x1', (worksheet) => worksheet.undo()],
            ];
            for (const [name, prepare, row, action] of actions) {
                it(`changes only the cell of the editor after ${name}`, () => {
                    const worksheet = jspreadsheet(root, { confirm: () => true, worksheets: [{ data: data(), search: true, pagination: 3 }] })[0];
                    prepare(worksheet);
                    worksheet.search('x');
                    const y = column(worksheet).indexOf(row);
                    const before = worksheet.getValueFromCoords(1, y);
                    worksheet.openEditor(worksheet.getCellFromCoords(1, y) as HTMLTableCellElement);
                    (worksheet.editor.cell!.children[0] as HTMLTextAreaElement).value = 'typed';

                    action(worksheet);
                    const saved = worksheet.getData();
                    expect(saved.find(([cell]) => cell === row)).to.eql([row, 'typed']);

                    worksheet.undo();
                    expect(worksheet.getData()).to.eql(saved.map((cells) => (cells[0] === row ? [row, before] : cells)));
                    worksheet.redo();
                    expect(worksheet.getData()).to.eql(saved);
                });
            }

            it('saves nothing when shiftRows deletes the row of the editor', () => {
                const worksheet = jspreadsheet(root, { confirm: () => true, worksheets: [{ data: data(), search: true, pagination: 3 }] })[0];
                worksheet.search('x');
                worksheet.openEditor(worksheet.getCell('B5') as HTMLTableCellElement);
                (worksheet.editor.cell!.children[0] as HTMLTextAreaElement).value = 'typed';
                worksheet.shiftRows(4, 1, false);
                expect(worksheet.editor.isOpen()).to.equal(false);
                expect(worksheet.getData()).to.eql(data().filter(([name]) => name !== 'x5'));
                expect(worksheet.history.canUndo()).to.equal(false);
            });
        });

        describe('with a formula that names the cell of a deleted row', () => {
            const rows = () => [
                ['x1', '1'],
                ['a2', '2'],
                ['a3', '3'],
                ['x4', '4'],
                ['total', '=SUM(B1:B4)'],
            ];

            function create() {
                return jspreadsheet(root, { confirm: () => true, worksheets: [{ data: rows(), search: true, pagination: 3 }] })[0];
            }

            function typeIn(worksheet: Jspreadsheet.WorksheetInstance, name: string) {
                worksheet.search('x');
                worksheet.openEditor(worksheet.getCell(name) as HTMLTableCellElement);
                (worksheet.editor.cell!.children[0] as HTMLTextAreaElement).value = '99';
            }

            it('keeps the redo step of an inserted row', () => {
                const worksheet = create();
                worksheet.insertRow(['x5', '7'], 2, false);
                typeIn(worksheet, 'B4');
                worksheet.undo();
                expect(worksheet.getData()).to.eql(rows());
                expect(worksheet.history.canUndo()).to.equal(false);
                worksheet.redo();
                expect(worksheet.getData()[3]).to.eql(['x5', '7']);
            });

            it('gives the old value back when a redo deletes the row and an undo inserts it again', () => {
                const worksheet = create();
                worksheet.deleteRow(3, 1);
                worksheet.undo();
                typeIn(worksheet, 'B4');
                worksheet.redo();
                expect(worksheet.editor.isOpen()).to.equal(false);
                worksheet.undo();
                expect(worksheet.getData()).to.eql(rows());
            });

            it('keeps the redo steps when shiftRows deletes the row', () => {
                const worksheet = create();
                worksheet.setValue('A1', 'x9');
                worksheet.undo();
                typeIn(worksheet, 'B4');
                worksheet.shiftRows(3, 1, false);
                expect(worksheet.history.canUndo()).to.equal(false);
                worksheet.redo();
                expect(worksheet.getValue('A1')).to.equal('x9');
            });
        });

        it('keeps the text when the undo of a sort merges cells that hide another row', () => {
            const worksheet = jspreadsheet(root, {
                confirm: () => true,
                worksheets: [{ data: [['a'], [''], ['c'], ['x'], ['y']], mergeCells: { A1: [1, 2] }, pagination: 4 }],
            })[0];
            worksheet.orderBy(0, 0);
            expect(worksheet.getData()).to.eql([['a'], ['c'], ['x'], ['y'], ['']]);
            worksheet.openEditor(worksheet.getCell('A2') as HTMLTableCellElement);
            (worksheet.editor.cell!.children[0] as HTMLTextAreaElement).value = 'typed';
            worksheet.undo();
            if (worksheet.editor.isOpen()) {
                worksheet.closeEditor(worksheet.editor.cell!, true);
            }
            expect(worksheet.getData()).to.eql([['a'], [''], ['typed'], ['x'], ['y']]);
        });

        it('gives no record to a change that a handler of the save keeps out of the history', () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: names.map((name) => [name, '']), pagination: 3 }],
                onchange: (instance, cell, x, y) => {
                    if (Number(x) === 0) {
                        instance.history.ignore = true;
                        instance.setValueFromCoords(1, Number(y), 'stamp');
                        instance.history.ignore = false;
                    }
                },
            })[0];
            worksheet.deleteRow(0, 1);
            typeInLastRow(worksheet);
            worksheet.undo();
            expect(worksheet.history.records.length).to.equal(1);
            expect(worksheet.getRowData(3)).to.eql(['typed', 'stamp']);
        });

        for (const [name, remove, left] of [
            ['a row', (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.deleteRow(0, 1), ['b', 'c', 'typed', 'e']],
            ['a column', (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.deleteColumn(1, 1), ['a', 'b', 'c', 'typed', 'e']],
        ] as const) {
            it(`keeps the record of the text when a handler of the save deletes ${name}`, () => {
                const worksheet = jspreadsheet(root, {
                    worksheets: [{ data: names.map((cell) => [cell, 'x', 'y']), pagination: 3 }],
                    onchange: (instance, cell, x, y, value) => {
                        if (value === 'typed') {
                            remove(instance);
                        }
                    },
                })[0];
                worksheet.deleteRow(0, 1);
                typeInLastRow(worksheet);
                worksheet.undo();
                expect(column(worksheet)).to.eql(left);
                expect(worksheet.editor.isOpen()).to.equal(false);
                worksheet.undo();
                expect(column(worksheet)).to.eql(left.map((value) => (value === 'typed' ? 'd' : value)));
            });
        }

        it('keeps an editor open when the undo changes its cell, and keeps the redo steps', () => {
            const worksheet = load();
            worksheet.setValue('A1', 'new');
            worksheet.setValue('A4', 'later');
            worksheet.undo();
            const cell = worksheet.getCell('A1') as HTMLTableCellElement;
            worksheet.openEditor(cell);
            worksheet.undo();
            expect(worksheet.editor.cell).to.equal(cell);
            worksheet.closeEditor(cell, true);
            expect(column(worksheet)).to.eql(names);
            expect(cell.textContent).to.equal('a');
            worksheet.redo();
            worksheet.redo();
            expect(column(worksheet)).to.eql(['new', 'b', 'c', 'later', 'e']);
        });

        it('keeps the typed text in a cell whose formula the undo of a delete restores', () => {
            const worksheet = jspreadsheet(root, {
                confirm: () => true,
                worksheets: [
                    {
                        data: [
                            ['n1', 'b1'],
                            ['n2', 'b2'],
                            ['n3', 'b3'],
                            ['x4', '=A2'],
                            ['n5', 'b5'],
                        ],
                        search: true,
                        pagination: 2,
                    },
                ],
            })[0];
            worksheet.deleteRow(1, 1);
            worksheet.search('x');
            const cell = worksheet.getCell('B3') as HTMLTableCellElement;
            worksheet.openEditor(cell);
            (cell.children[0] as HTMLTextAreaElement).value = 'typed';
            worksheet.undo();
            expect([worksheet.getValue('B4'), cell.textContent]).to.eql(['typed', 'typed']);
            worksheet.undo();
            expect(worksheet.getValue('B4')).to.equal('=A2');
        });

        it('keeps the typed text in a cell that has a formula', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: [['1'], ['2'], ['=A1*2'], ['4']], pagination: 3 }] })[0];
            typeInLastRow(worksheet);
            worksheet.shiftRows(0, 1, true);
            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(worksheet.getValue('A4')).to.equal('typed');
            worksheet.undo();
            expect(worksheet.getValue('A4')).to.equal('=A1*2');
        });

        it('gives the save of a custom editor that loses the focus its own undo step', () => {
            const type = {
                openEditor: (td: HTMLTableCellElement) => {
                    td.innerHTML = '<input>';
                },
                closeEditor: () => 'typed',
                updateCell: (td: HTMLTableCellElement, value: string) => {
                    td.textContent = value;
                },
            };
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: names.map((name) => [name]), columns: [{ type: type as unknown as Jspreadsheet.CustomEditor }], pagination: 3 }],
                // In a browser, the input loses the focus when its row leaves the table
                onrowsattached: (instance) => {
                    if (instance.editor.cell) {
                        instance.closeEditor(instance.editor.cell, true);
                    }
                },
            })[0];
            worksheet.deleteRow(0, 1);
            worksheet.openEditor(worksheet.getCell('A3') as HTMLTableCellElement);
            worksheet.undo();
            expect(column(worksheet)).to.eql(['a', 'b', 'c', 'typed', 'e']);
            worksheet.undo();
            expect(column(worksheet)).to.eql(names);
        });

        it('gives the focus to the cell of the tab stop', async () => {
            const worksheet = load();
            await new Promise((resolve) => setTimeout(resolve));
            worksheet.deleteRow(0, 1);
            worksheet.updateSelectionFromCoords(0, 2, 0, 2);
            typeInLastRow(worksheet);
            (worksheet.editor.cell!.children[0] as HTMLTextAreaElement).focus();
            worksheet.undo();
            expect(document.activeElement).to.equal(worksheet.tbody.querySelector('td[tabindex="0"]'));
        });

        it('gives the typed text its own undo step when the row leaves the window of the row source mode', () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [{ columns: [{}], tableOverflow: true, tableHeight: '200px', rowSource: { count: 1000, buffer: 5, row: (y) => [`a${y}`] } }],
            })[0];
            worksheet.setHeight(1, 50);
            const cell = worksheet.getCellFromCoords(0, 2) as HTMLTableCellElement;
            worksheet.openEditor(cell);
            (cell.children[0] as HTMLTextAreaElement).value = 'typed';
            // jsdom has no layout, so the undo of the height scrolls the window itself
            const { setHeight } = worksheet;
            worksheet.setHeight = (...args: unknown[]) => {
                (setHeight as (...args: unknown[]) => void).apply(worksheet, args);
                worksheet.scrollToRow(500);
            };
            worksheet.undo();
            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(cell.isConnected).to.equal(false);
            const record = worksheet.history.records.at(-1) as { records: object[] };
            expect(record.records).to.eql([{ x: 0, y: 2, col: 0, row: 2, value: 'typed', oldValue: 'a2' }]);
        });

        it('writes history and events again after an undo that throws', () => {
            let fails = false;
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['a']],
                        columns: [
                            {
                                render: () => {
                                    if (fails) {
                                        throw new Error('render');
                                    }
                                },
                            },
                        ],
                    },
                ],
            })[0];
            worksheet.setValue('A1', 'b');
            fails = true;
            expect(() => worksheet.undo()).to.throw('render');
            expect([worksheet.parent.ignoreEvents, worksheet.history.ignore]).to.eql([false, false]);
        });

        it('keeps no record of the text while the application ignores the history', () => {
            const worksheet = load();
            worksheet.deleteRow(0, 1);
            typeInLastRow(worksheet);

            worksheet.history.ignore = true;
            worksheet.undo();

            expect(worksheet.history.ignore).to.equal(true);
            expect(column(worksheet)).to.eql(['a', 'b', 'c', 'typed', 'e']);
            expect(worksheet.history.canUndo()).to.equal(false);
            expect(worksheet.history.canRedo()).to.equal(true);
        });
    });

    describe('a move of the row or the column of the editor', () => {
        it('keeps the focus in the only row of a page when the row moves to its own place', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a'], ['b'], ['c']], pagination: 1 }] })[0];
            worksheet.page(1);
            worksheet.openEditor(worksheet.getCell('A2') as HTMLTableCellElement);
            const input = worksheet.editor.cell!.children[0];
            expect(document.activeElement).to.equal(input);
            worksheet.moveRow(1, 1);
            expect(worksheet.editor.isOpen()).to.equal(true);
            expect(document.activeElement).to.equal(input);
        });

        // In a browser, an element loses the focus when it moves in the document
        function blurOnMove(parent: Element, input: HTMLElement) {
            const insert = parent.insertBefore.bind(parent);
            parent.insertBefore = <T extends Node>(node: T, child: Node | null) => {
                if (node.contains(input)) {
                    input.blur();
                }
                return insert(node, child);
            };
        }

        for (const [name, move, moved] of [
            ['moveRow', (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.moveRow(0, 2), 'A3'],
            ['moveColumn', (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.moveColumn(0, 1), 'B1'],
        ] as const) {
            it(`keeps the editor open with its text and the focus after ${name}`, async () => {
                const worksheet = jspreadsheet(root, {
                    worksheets: [
                        {
                            data: [
                                ['a', 'b'],
                                ['c', 'd'],
                                ['e', 'f'],
                            ],
                        },
                    ],
                })[0];
                await new Promise((resolve) => setTimeout(resolve));
                const cell = worksheet.getCell('A1') as HTMLTableCellElement;
                worksheet.openEditor(cell);
                const input = cell.children[0] as HTMLTextAreaElement;
                input.focus();
                input.value = 'typed';
                blurOnMove(name === 'moveRow' ? worksheet.tbody : cell.parentElement!, input);

                move(worksheet);
                expect(worksheet.editor.cell).to.equal(cell);
                expect(document.activeElement).to.equal(input);
                expect(worksheet.getData().flat()).to.have.members(['a', 'b', 'c', 'd', 'e', 'f']);

                worksheet.closeEditor(cell, true);
                expect(worksheet.getValue(moved)).to.equal('typed');
                expect(worksheet.getData().flat()).to.have.members(['typed', 'b', 'c', 'd', 'e', 'f']);
            });
        }
    });

    describe('closeEditor without an open editor', () => {
        it('does nothing for a cell that is not edited', () => {
            const events: string[] = [];
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: [['a', 'b']] }],
                oneditionend: () => events.push('oneditionend'),
            })[0];
            const cell = worksheet.getCell('A1');

            worksheet.closeEditor(cell, false);
            worksheet.closeEditor(cell, true);

            // No editor was opened
            expect(worksheet.editor.cell).to.equal(null);
            expect(cell.textContent).to.equal('a');
            expect(worksheet.getData()).to.deep.equal([['a', 'b']]);
            expect(events).to.deep.equal([]);
        });

        it('keeps the editor of another cell open', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a', 'b']] }] })[0];
            const a1 = worksheet.getCell('A1');
            const b1 = worksheet.getCell('B1');

            worksheet.openEditor(a1);
            worksheet.closeEditor(b1, true);

            expect(worksheet.editor.cell).to.equal(a1);
            expect(a1.classList.contains('editor')).to.equal(true);
            expect(b1.textContent).to.equal('b');

            a1.querySelector<HTMLInputElement | HTMLTextAreaElement>('input, textarea')!.value = 'typed';
            worksheet.closeEditor(a1, true);
            expect(worksheet.getData()).to.deep.equal([['typed', 'b']]);
        });
    });

    describe('Cells without an editor', () => {
        it('does not edit a cell of type hidden', () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: [['id-7', '']], columns: [{ type: 'hidden' }, { type: 'text' }] }],
            })[0];
            const cell = worksheet.getCell('A1');

            worksheet.openEditor(cell);
            expect(worksheet.editor.cell).to.equal(null);

            worksheet.closeEditor(cell, false);
            worksheet.closeEditor(cell, true);
            expect(worksheet.editor.cell).to.equal(null);
            expect(worksheet.getValueFromCoords(0, 0)).to.equal('id-7');
        });

        it('does not edit a cell of a custom type without openEditor', () => {
            const events: string[] = [];
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['a']],
                        columns: [
                            {
                                type: {
                                    createCell: (td, value) => {
                                        // The values of the column are text
                                        td.textContent = value as string;
                                        return td;
                                    },
                                },
                            },
                        ],
                    },
                ],
                oncreateeditor: () => events.push('oncreateeditor'),
            })[0];
            const cell = worksheet.getCell('A1');

            worksheet.openEditor(cell);

            expect(worksheet.editor.cell).to.equal(null);
            expect(cell.classList.contains('editor')).to.equal(false);
            expect(events).to.deep.equal([]);
        });

        it('closes the editor of a custom type without closeEditor and keeps the value', () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['a'], ['b']],
                        columns: [
                            {
                                type: {
                                    createCell: (td, value) => {
                                        // The values of the column are text
                                        td.textContent = value as string;
                                        return td;
                                    },
                                    openEditor: (td) => {
                                        td.classList.add('editor');
                                        td.innerHTML = '<input>';
                                    },
                                },
                            },
                        ],
                    },
                ],
            })[0];

            const a1 = worksheet.getCell('A1');
            worksheet.openEditor(a1);
            expect(worksheet.editor.cell).to.equal(a1);
            worksheet.closeEditor(a1, true);
            expect(worksheet.editor.cell).to.equal(null);
            expect(a1.textContent).to.equal('a');

            const a2 = worksheet.getCell('A2');
            worksheet.openEditor(a2);
            worksheet.closeEditor(a2, false);
            expect(worksheet.editor.cell).to.equal(null);
            expect(a2.textContent).to.equal('b');
            expect(worksheet.getData()).to.deep.equal([['a'], ['b']]);
        });
    });
});

describe('The editor of a worksheet', () => {
    it('saves and closes when openEditor opens the editor of another cell, and stays when it opens the same cell', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['1', '2']] }] })[0];
        const [first, second] = [worksheet.getCell('A1'), worksheet.getCell('B1')];
        worksheet.openEditor(first);
        const editor = first.firstElementChild as HTMLTextAreaElement;
        editor.value = '7';
        worksheet.openEditor(first);
        expect([first.firstElementChild, editor.value]).to.eql([editor, '7']);

        worksheet.openEditor(second);
        expect([first.textContent, first.classList.contains('editor'), worksheet.getValue('A1')]).to.eql(['7', false, '7']);
        expect([second.classList.contains('editor'), worksheet.editor.cell]).to.eql([true, second]);
        worksheet.closeEditor(second, false);
        expect(second.textContent).to.equal('2');
    });

    const create = (options?: Jspreadsheet.WorksheetOptions) =>
        jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['a', 'b'],
                        ['c', 'd'],
                    ],
                    ...options,
                },
            ],
        })[0];

    it('is closed before an editor opens', () => {
        const worksheet = create();

        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(worksheet.editor.cell).to.equal(null);
        expect(worksheet.editor.x).to.equal(-1);
        expect(worksheet.editor.y).to.equal(-1);
    });

    it('keeps the cell, its position and its HTML while the editor is open', () => {
        const worksheet = create();
        const cell = worksheet.getCell('B2');

        worksheet.openEditor(cell);

        expect(worksheet.editor.isOpen()).to.equal(true);
        expect(worksheet.editor.cell).to.equal(cell);
        expect(worksheet.editor.x).to.equal(1);
        expect(worksheet.editor.y).to.equal(1);
        expect(worksheet.editor.html).to.equal('d');

        worksheet.closeEditor(cell, false);

        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(worksheet.editor.cell).to.equal(null);
        expect(worksheet.editor.html).to.equal('');
        expect(cell.innerHTML).to.equal('d');
    });

    it('restores the HTML of the cell when the value does not change', () => {
        const worksheet = create();
        const cell = worksheet.getCell('A1');

        worksheet.openEditor(cell);
        worksheet.closeEditor(cell, true);

        expect(cell.innerHTML).to.equal('a');
        expect(worksheet.history.records.length).to.equal(0);
    });

    it('stays closed for a column type without an editor', () => {
        const worksheet = create({ columns: [{ type: 'checkbox' }, { type: 'hidden' }] });

        worksheet.openEditor(worksheet.getCell('A1'));
        expect(worksheet.editor.isOpen()).to.equal(false);

        worksheet.openEditor(worksheet.getCell('B1'));
        expect(worksheet.editor.isOpen()).to.equal(false);
    });

    it('gives the filter of a dropdown the column and the row as text', () => {
        const calls: string[][] = [];
        const worksheet = create({
            columns: [
                {
                    type: 'dropdown',
                    source: ['a', 'c'],
                    filter: (element, cell, x, y, source) => {
                        calls.push([x, y]);
                        return source!;
                    },
                },
            ],
        });

        worksheet.openEditor(worksheet.getCell('A2'));

        expect(calls).to.deep.equal([['0', '1']]);
        expect(worksheet.editor.x).to.equal(0);
        expect(worksheet.editor.y).to.equal(1);
    });

    it('saves the value typed in the text editor', () => {
        const worksheet = create();
        const cell = worksheet.getCell('A1');

        worksheet.openEditor(cell);
        (cell.children[0] as HTMLInputElement).value = 'x';
        worksheet.closeEditor(cell, true);

        expect(worksheet.getValue('A1')).to.equal('x');
        expect(cell.classList.contains('editor')).to.equal(false);
        expect(worksheet.history.records.length).to.equal(1);
    });

    it('opens the text editor without the value when empty is true', () => {
        const worksheet = create();
        const cell = worksheet.getCell('A1');

        worksheet.openEditor(cell, true);

        expect((cell.children[0] as HTMLInputElement).value).to.equal('');
    });

    it('saves 0 for an empty numeric cell, or an empty value with allowEmpty', () => {
        const worksheet = create({ columns: [{ type: 'numeric' }, { type: 'numeric', allowEmpty: true }], data: [[1, 2]] });

        worksheet.openEditor(worksheet.getCell('A1'));
        (worksheet.getCell('A1').children[0] as HTMLInputElement).value = '';
        worksheet.closeEditor(worksheet.getCell('A1'), true);

        worksheet.openEditor(worksheet.getCell('B1'));
        (worksheet.getCell('B1').children[0] as HTMLInputElement).value = '';
        worksheet.closeEditor(worksheet.getCell('B1'), true);

        expect(worksheet.options.data[0]).to.deep.equal([0, '']);
    });

    it('toggles a checkbox when its editor opens', () => {
        const worksheet = create({ columns: [{ type: 'checkbox' }], data: [[false]] });

        worksheet.openEditor(worksheet.getCell('A1'));

        expect(worksheet.options.data[0][0]).to.equal(true);
    });

    it('dispatches the events of the edition', () => {
        const events: (Jspreadsheet.CellValue | undefined)[][] = [];
        // The events are options of the spreadsheet
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a', 'b']] }],
            oneditionstart: (instance, cell, x, y) => events.push(['start', x, y]),
            oncreateeditor: (instance, cell, x, y) => events.push(['create', x, y]),
            oneditionend: (instance, cell, x, y, value, save) => events.push(['end', x, y, value, save]),
        })[0];
        const cell = worksheet.getCell('B1');

        worksheet.openEditor(cell);
        (cell.children[0] as HTMLInputElement).value = 'z';
        worksheet.closeEditor(cell, true);

        expect(events).to.deep.equal([
            ['start', 1, 0],
            ['create', 1, 0],
            ['end', 1, 0, 'z', true],
        ]);
    });
});

describe('The text editor and line breaks', () => {
    function altEnter(editor: HTMLElement) {
        editor.dispatchEvent(new window.KeyboardEvent('keydown', { bubbles: true, cancelable: true, key: 'Enter', keyCode: 13, which: 13, altKey: true }));
    }

    it('keeps the line breaks of a value when the editor saves it as it is', () => {
        const changes: unknown[] = [];
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: [['a\nb']] }],
            onchange: (instance, cell, x, y, value) => {
                changes.push(value);
            },
        });
        const cell = worksheet.getCell('A1');

        worksheet.openEditor(cell);
        expect((cell.children[0] as HTMLTextAreaElement).value).to.equal('a\nb');
        worksheet.closeEditor(cell, true);

        expect(worksheet.getValue('A1')).to.equal('a\nb');
        expect(changes).to.eql([]);
    });

    it('shows one line without wrap in a cell without word wrap, and keeps the wrap of word wrap', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['a', 'b']], columns: [{}, { wordWrap: true }] }] });

        worksheet.openEditor(worksheet.getCell('A1'));
        const editor = worksheet.getCell('A1').children[0];
        expect([editor.tagName, editor.getAttribute('rows'), editor.getAttribute('wrap')]).to.eql(['TEXTAREA', '1', 'off']);
        worksheet.closeEditor(worksheet.getCell('A1'), false);

        worksheet.openEditor(worksheet.getCell('B1'));
        const wrapped = worksheet.getCell('B1').children[0];
        expect([wrapped.tagName, wrapped.getAttribute('rows'), wrapped.getAttribute('wrap')]).to.eql(['TEXTAREA', null, null]);
    });

    it('adds a line break at the caret with Alt+Enter in a cell without word wrap, and replaces the selected text', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['abcd']] }] });
        const cell = worksheet.getCell('A1');
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.openEditor(cell);
        const editor = cell.children[0] as HTMLTextAreaElement;
        const inputs: string[] = [];
        editor.addEventListener('input', () => inputs.push(editor.value));

        editor.setSelectionRange(1, 3);
        altEnter(editor);

        expect(worksheet.editor.isOpen()).to.equal(true);
        expect(editor.value).to.equal('a\nd');
        expect([editor.selectionStart, editor.selectionEnd]).to.eql([2, 2]);
        expect(inputs).to.eql(['a\nd']);

        worksheet.closeEditor(cell, true);
        expect(worksheet.getValue('A1')).to.equal('a\nd');
    });

    it('closes the editor of another type with Alt+Enter, as with Enter', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['#ff0000']], columns: [{ type: 'color' }] }] });
        const cell = worksheet.getCell('A1');
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.openEditor(cell);
        const editor = cell.children[0] as HTMLInputElement;
        let blurred = false;
        editor.addEventListener('blur', () => {
            blurred = true;
        });
        editor.focus();

        altEnter(editor);

        expect(blurred).to.equal(true);
        // The color picker closes on its own events, which jsdom does not send
        worksheet.closeEditor(cell, false);
    });
});

describe('The editor leaves with its cell', () => {
    function typeIn(worksheet: Jspreadsheet.WorksheetInstance, x: number, y: number) {
        const cell = worksheet.records[y][x].element;
        worksheet.openEditor(cell);
        cell.querySelector<HTMLInputElement | HTMLTextAreaElement>('input, textarea')!.value = 'typed';
        return cell;
    }

    describe('A change that removes the cell from the table saves and closes the editor (issue #190)', () => {
        it('closes the editor when a search hides its row', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: rows(20), search: true }] })[0];
            typeIn(worksheet, 1, 0);

            worksheet.search('5');

            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(worksheet.getValueFromCoords(1, 0)).to.equal('typed');
            expect(worksheet.getValueFromCoords(1, 15)).to.equal('');
        });

        it('closes the editor without a save when setData replaces the data', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: rows(20) }] })[0];
            typeIn(worksheet, 1, 0);

            worksheet.setData([
                ['new', 'data'],
                ['more', 'data'],
            ]);

            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(worksheet.getData()).to.eql([
                ['new', 'data'],
                ['more', 'data'],
            ]);
        });

        it('closes the editor when the grid goes to another page', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: rows(9), pagination: 3 }] })[0];
            typeIn(worksheet, 1, 0);

            worksheet.page(1);

            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(worksheet.getValueFromCoords(1, 0)).to.equal('typed');
            expect(worksheet.getValueFromCoords(1, 3)).to.equal('');
        });

        it('closes the editor when a move takes its row to another page', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: rows(9), pagination: 3 }] })[0];
            typeIn(worksheet, 1, 0);

            worksheet.moveRow(0, 5);

            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(worksheet.getValueFromCoords(1, 5)).to.equal('typed');
            expect(worksheet.getValueFromCoords(1, 0)).to.equal('');
        });

        it('closes the editor when a filter hides its row', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: rows(6), filters: true }] })[0];
            worksheet.openFilter(0);
            const dropdown = worksheet.filter!.children[1].querySelector<DropdownElement>('.jdropdown')!.dropdown;
            typeIn(worksheet, 1, 0);

            dropdown.setValue(['3']);
            dropdown.close();

            expect(worksheet.view.results).to.eql([3]);
            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(worksheet.getValueFromCoords(1, 0)).to.equal('typed');
        });

        it('closes the editor when the undo of a delete pushes its row to the next page', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: rows(9), pagination: 3 }] })[0];
            worksheet.deleteRow(0, 1);
            typeIn(worksheet, 1, 2);

            worksheet.undo();

            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(worksheet.getRowData(3)).to.eql(['3', 'typed']);
        });

        it('closes the editor without a save when oneditordetach returns true', () => {
            const calls: number[][] = [];
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: rows(9), pagination: 3 }],
                oneditordetach: (instance, cell, x, y) => {
                    calls.push([Number(x), Number(y)]);
                    return true;
                },
            })[0];
            typeIn(worksheet, 1, 0);

            worksheet.page(1);

            expect(calls).to.eql([[1, 0]]);
            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(worksheet.getValueFromCoords(1, 0)).to.equal('');
        });
    });

    it('closes the editor when an insert pushes its row to the next page (issue #225)', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: rows(9), pagination: 3 }] })[0];
        typeIn(worksheet, 1, 2);

        worksheet.insertRow(1, 0, true);

        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(worksheet.getValueFromCoords(1, 3)).to.equal('typed');
    });

    it('keeps the editor open when the new page of the lazy loading holds its row (issue #193)', async () => {
        // The grid loads one page at a time. Let the loads of the tests before end.
        await new Promise((resolve) => setTimeout(resolve, 150));
        const worksheet = jspreadsheet(root, { worksheets: [{ data: rows(300), lazyLoading: true, tableOverflow: true }] })[0];
        worksheet.content.dispatchEvent(new window.WheelEvent('wheel', { deltaY: 100 }));
        await new Promise((resolve) => setTimeout(resolve, 150));
        expect(worksheet.tbody.contains(worksheet.records[0][1].element)).to.equal(false);

        worksheet.updateSelectionFromCoords(1, 70, 1, 70);
        const cell = typeIn(worksheet, 1, 70);
        worksheet.first(false, true);

        expect(worksheet.tbody.contains(worksheet.records[0][1].element)).to.equal(true);
        expect(worksheet.editor.isOpen()).to.equal(true);
        expect(worksheet.editor.cell).to.equal(cell);
        worksheet.closeEditor(cell, false);
    });

    describe('A hidden row (issue #205)', () => {
        it('does not take the tab stop when the selection starts in it', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ minDimensions: [4, 8] }] })[0];
            worksheet.hideRow(5);

            worksheet.updateSelectionFromCoords(1, 5, 1, 5);

            const stops = [...worksheet.table.querySelectorAll<HTMLElement>('[tabindex="0"]')];
            expect(stops).to.have.length(1);
            expect((stops[0].parentNode as HTMLElement).style.display).to.not.equal('none');
        });

        it('saves and closes the editor of the row that hideRow hides', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: rows(8) }] })[0];
            worksheet.updateSelectionFromCoords(1, 2, 1, 2);
            typeIn(worksheet, 1, 2);

            worksheet.hideRow(2);

            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(worksheet.getValueFromCoords(1, 2)).to.equal('typed');
        });

        it('makes the next row that shows the active cell, also when another cell was active', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ minDimensions: [4, 8] }] })[0];
            worksheet.hideRow(5);
            worksheet.updateSelectionFromCoords(3, 7, 3, 7);

            worksheet.updateSelectionFromCoords(1, 5, 1, 5);

            const active = worksheet.selection.activeCell!;
            expect([active.getAttribute('data-x'), active.getAttribute('data-y')]).to.eql(['1', '6']);
        });

        it('does not take the tab stop in the row source mode', async () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [{ minDimensions: [3, 1], tableOverflow: true, rowSource: { count: 1000, buffer: 20, row: (y) => [`a${y}`, `b${y}`, `c${y}`] } }],
            })[0];
            await new Promise((resolve) => setTimeout(resolve));
            worksheet.hideRow(5);

            worksheet.updateSelectionFromCoords(1, 5, 1, 5);

            const stops = [...worksheet.table.querySelectorAll<HTMLElement>('[tabindex="0"]')];
            expect(stops).to.have.length(1);
            expect((stops[0].parentNode as HTMLElement).style.display).to.not.equal('none');
        });
    });

    describe('A column of width 0 (issue #216)', () => {
        it('gives the tab stop to a column with a width when setWidth makes the active column 0 wide', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ minDimensions: [3, 2] }] })[0];
            worksheet.updateSelectionFromCoords(1, 0, 1, 0);

            worksheet.setWidth(1, 0);

            expect(worksheet.selection.activeCell!.getAttribute('data-x')).to.not.equal('1');
        });

        it('saves and closes the editor of a column that setWidth makes 0 wide', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: rows(4) }] })[0];
            worksheet.updateSelectionFromCoords(1, 2, 1, 2);
            typeIn(worksheet, 1, 2);

            worksheet.setWidth(1, 0);

            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(worksheet.getValueFromCoords(1, 2)).to.equal('typed');
        });

        it('saves and closes the editor of the column that hideColumn hides', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: rows(4) }] })[0];
            worksheet.updateSelectionFromCoords(1, 2, 1, 2);
            typeIn(worksheet, 1, 2);

            worksheet.hideColumn(1);

            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(worksheet.getValueFromCoords(1, 2)).to.equal('typed');
        });

        it('does not make the first column the active cell of selectAll when it is 0 wide', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ minDimensions: [3, 2], columns: [{ width: 0 }, {}, {}] }] })[0];

            worksheet.selectAll();

            expect(worksheet.selection.activeCell!.getAttribute('data-x')).to.equal('1');
        });

        it('makes the cell that down starts from the active cell of selectAll, also when another cell was active', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ minDimensions: [3, 4], columns: [{ width: 0 }, {}, {}] }] })[0];
            worksheet.updateSelectionFromCoords(2, 2, 2, 2);

            worksheet.selectAll();

            const active = worksheet.selection.activeCell!;
            expect([active.getAttribute('data-x'), active.getAttribute('data-y')]).to.eql(['1', '0']);
            worksheet.down();
            expect(worksheet.selection.range!.map(Number)).to.eql([1, 1, 1, 1]);
        });

        it('moves down into a column with a width', () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ minDimensions: [3, 2], columns: [{ width: 0 }, {}, {}] }] })[0];
            worksheet.selectAll();

            worksheet.down();

            expect(worksheet.selection.range!.map(Number)).to.eql([1, 1, 1, 1]);
        });
    });
});

describe('a change of the cell of an open editor', () => {
    function open(worksheet: Jspreadsheet.WorksheetInstance, name = 'B1', text?: string) {
        worksheet.openEditor(worksheet.getCell(name) as HTMLTableCellElement);
        const input = worksheet.editor.cell!.children[0] as HTMLTextAreaElement;
        if (text !== undefined) {
            input.value = text;
        }
        return input;
    }

    const load = (options: Partial<Jspreadsheet.WorksheetOptions> = {}) => jspreadsheet(root, { worksheets: [{ data: [['a', 'b', 'c']], ...options }] })[0];

    it('keeps the editor with its text, and the typed text wins', () => {
        const worksheet = load();
        const input = open(worksheet, 'B1', 'typed');

        worksheet.setValue('B1', 'other');

        const cell = worksheet.getCell('B1') as HTMLTableCellElement;
        expect(cell.firstChild).to.equal(input);
        expect(input.value).to.equal('typed');
        expect(worksheet.getValue('B1')).to.equal('other');

        worksheet.closeEditor(cell, true);
        expect([worksheet.getValue('B1'), cell.textContent]).to.eql(['typed', 'typed']);
        worksheet.undo();
        expect([worksheet.getValue('B1'), cell.textContent]).to.eql(['other', 'other']);
    });

    it('shows the new value when the editor closes without a save or without a change', () => {
        const worksheet = load();
        const cell = worksheet.getCell('B1') as HTMLTableCellElement;
        open(worksheet, 'B1', 'typed');
        worksheet.setValue('B1', 'one');
        worksheet.closeEditor(cell, false);
        expect([worksheet.getValue('B1'), cell.textContent]).to.eql(['one', 'one']);

        open(worksheet);
        worksheet.setValue('B1', 'two');
        worksheet.closeEditor(cell, true);
        expect([worksheet.getValue('B1'), cell.textContent]).to.eql(['two', 'two']);
        expect(worksheet.history.records.length).to.equal(2);
    });

    it('keeps the editor of a formula that calculates again', () => {
        const worksheet = load({ data: [[1, '=A1+1', 'c']] });
        const cell = worksheet.getCell('B1') as HTMLTableCellElement;
        const input = open(worksheet);

        worksheet.setValue('A1', 5);
        expect(cell.firstChild).to.equal(input);

        worksheet.closeEditor(cell, false);
        expect([worksheet.getValue('B1'), cell.textContent]).to.eql(['=A1+1', '6']);
    });

    it('keeps the picker of a dropdown, and the color of a color cell follows the change', () => {
        const worksheet = load({
            data: [['x', '#ff0000']],
            columns: [{ type: 'dropdown', source: ['x', 'y', 'z'] }, { type: 'color' }],
        });
        const dropdown = worksheet.getCell('A1') as HTMLTableCellElement;
        worksheet.openEditor(dropdown);
        worksheet.setValue('A1', 'y');
        worksheet.closeEditor(dropdown, true);
        expect([worksheet.getValue('A1'), dropdown.textContent]).to.eql(['y', 'y']);

        const color = worksheet.getCell('B1') as HTMLTableCellElement;
        worksheet.openEditor(color);
        worksheet.setValue('B1', '#00ff00');
        worksheet.closeEditor(color, false);
        expect([worksheet.getValue('B1'), color.textContent, color.style.color]).to.eql(['#00ff00', '#00ff00', 'rgb(0, 255, 0)']);
    });

    it('shows the changes in a cell whose custom editor leaves its content', () => {
        const type = {
            openEditor: () => undefined,
            closeEditor: (td: HTMLTableCellElement, save: boolean) => (save ? 'picked' : undefined),
            setValue: (td: HTMLTableCellElement, value: string) => {
                td.textContent = value;
            },
        };
        const worksheet = load({ columns: [{}, { type: type as unknown as Jspreadsheet.CustomEditor }, {}] });
        const cell = worksheet.getCell('B1') as HTMLTableCellElement;
        worksheet.openEditor(cell);

        for (const value of ['one', 'two']) {
            worksheet.setValue('B1', value);
            expect(cell.textContent).to.equal(value);
        }
        worksheet.closeEditor(cell, false);
        expect(cell.textContent).to.equal('two');

        worksheet.openEditor(cell);
        worksheet.closeEditor(cell, true);
        expect([worksheet.getValue('B1'), cell.textContent]).to.eql(['picked', 'picked']);
    });

    // The editor rewrites these values, also when the user changes nothing
    const rewritten: [string, Jspreadsheet.Column, Jspreadsheet.CellValue, Jspreadsheet.CellValue][] = [
        ['text with a line break of Windows', {}, 'a\r\nb', 'new'],
        ['html', { type: 'html' }, 'a & b', 'new'],
        ['calendar', { type: 'calendar', options: { format: 'DD/MM/YYYY' } }, '05/03/2024', '2024-06-07'],
        ['numeric with a mask', { type: 'numeric', mask: '#,##0.00' }, '1,234.50', 7],
        ['image', { type: 'image' }, 'no image', 'data:image/png;base64,AA'],
    ];
    for (const [name, column, before, after] of rewritten) {
        it(`keeps the new value of a cell when the user changes nothing: ${name}`, () => {
            const worksheet = load({ data: [[before]], columns: [column] });
            const cell = worksheet.getCell('A1') as HTMLTableCellElement;
            worksheet.openEditor(cell);
            worksheet.setValue('A1', after);
            worksheet.closeEditor(cell, true);
            expect(worksheet.getValue('A1')).to.equal(after);
        });
    }

    for (const [name, change, formula, result] of [
        ['insertRow', (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.insertRow(1, 0, true), '=A3+1', '11'],
        ['deleteRow', (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.deleteRow(0, 1), '=A1+1', '11'],
    ] as const) {
        it(`keeps the new references of a formula after ${name}`, () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: [[1], [10], ['=A2+1']] }] })[0];
            const cell = worksheet.getCell('A3') as HTMLTableCellElement;
            worksheet.openEditor(cell);
            change(worksheet);
            worksheet.closeEditor(cell, true);
            const y = Number(cell.getAttribute('data-y'));
            expect([worksheet.getValueFromCoords(0, y), cell.textContent]).to.eql([formula, result]);
        });
    }

    it('keeps the new date when Enter chooses the day that the calendar opened with', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['2024-03-05']], columns: [{ type: 'calendar' }] }] })[0];
        const cell = worksheet.getCell('A1') as HTMLTableCellElement;
        const edit = (keys: string[]) => {
            worksheet.openEditor(cell);
            worksheet.setValue('A1', '2024-06-07');
            for (const key of keys) {
                cell.children[0].dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true }));
            }
            if (worksheet.editor.isOpen()) {
                worksheet.closeEditor(cell, true);
            }
            return worksheet.getValue('A1');
        };
        expect(edit(['Enter'])).to.equal('2024-06-07');
        worksheet.setValue('A1', '2024-03-05');
        expect(edit(['ArrowRight', 'Enter'])).to.equal('2024-03-06 00:00:00');
    });

    it('shows the value that closeEditor of a custom type sets itself', () => {
        const type = {
            openEditor: () => undefined,
            closeEditor: (td: HTMLTableCellElement, save: boolean, x: number, y: number, instance: Jspreadsheet.WorksheetInstance) => {
                instance.setValueFromCoords(x, y, 'set');
                return 'set';
            },
            updateCell: (td: HTMLTableCellElement, value: string) => {
                td.textContent = value;
            },
        };
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['old']], columns: [{ type: type as unknown as Jspreadsheet.CustomEditor }] }] })[0];
        const cell = worksheet.getCell('A1') as HTMLTableCellElement;
        worksheet.openEditor(cell);
        worksheet.closeEditor(cell, true);
        expect([worksheet.getValue('A1'), cell.textContent]).to.eql(['set', 'set']);
    });

    it('saves the text that the user types over the value, also when it is the old value', () => {
        const worksheet = load({ data: [['5']] });
        const cell = worksheet.getCell('A1') as HTMLTableCellElement;
        worksheet.openEditor(cell, true);
        worksheet.setValue('A1', '9');
        (cell.children[0] as HTMLTextAreaElement).value = '5';
        worksheet.closeEditor(cell, true);
        expect([worksheet.getValue('A1'), cell.textContent]).to.eql(['5', '5']);
    });

    it('gives the cell the color of its new value and calls the render of the column with the cell', () => {
        const rendered: HTMLElement[] = [];
        const worksheet = load({
            data: [[1, '=A1*2']],
            columns: [{}, { type: 'numeric', mask: '0;[Red]-0', render: (td) => rendered.push(td as HTMLElement) }],
        });
        const cell = worksheet.getCell('B1') as HTMLTableCellElement;
        for (const [value, red] of [
            [-5, true],
            [5, false],
        ] as const) {
            open(worksheet);
            rendered.length = 0;
            worksheet.setValue('A1', value);
            worksheet.closeEditor(cell, false);
            expect([cell.classList.contains('red'), rendered]).to.eql([red, [cell]]);
        }
    });

    it('gives a custom type the cell itself, and saves the value that its editor gives', () => {
        const widgets = new WeakMap<HTMLElement, (value: unknown) => void>();
        const type = {
            createCell: (td: HTMLTableCellElement, value: unknown) => {
                const show = (text: unknown) => {
                    td.textContent = `*${text as string}`;
                };
                widgets.set(td, show);
                show(value);
                return td;
            },
            updateCell: (td: HTMLTableCellElement, value: unknown) => widgets.get(td)!(value),
            openEditor: () => undefined,
            closeEditor: (td: HTMLTableCellElement, save: boolean) => (save ? 'b' : undefined),
        };
        const worksheet = load({ columns: [{}, { type: type as unknown as Jspreadsheet.CustomEditor }, {}] });
        const cell = worksheet.getCell('B1') as HTMLTableCellElement;
        worksheet.openEditor(cell);
        worksheet.setValue(['A1', 'B1', 'C1'], 'x');
        expect(worksheet.getData()).to.eql([['x', 'x', 'x']]);
        expect(cell.textContent).to.equal('*x');
        // The editor gives the value from before the change
        worksheet.closeEditor(cell, true);
        expect([worksheet.getValue('B1'), cell.textContent]).to.eql(['b', '*b']);

        worksheet.openEditor(cell);
        worksheet.setValue('B1', 'y');
        worksheet.closeEditor(cell, false);
        expect(cell.textContent).to.equal('*y');
    });

    it('closes without a save when setMerge hides the cell', () => {
        const worksheet = load();
        open(worksheet, 'B1', 'typed');

        worksheet.setMerge('A1', 2, 1);
        expect(worksheet.editor.isOpen()).to.equal(false);

        worksheet.undo();
        const cell = worksheet.getCell('B1') as HTMLTableCellElement;
        expect([worksheet.getValue('B1'), cell.textContent, cell.classList.contains('editor')]).to.eql(['b', 'b', false]);
    });

    it('saves and closes when a merged range shows with another column', () => {
        const detached: [number, number][] = [];
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a', 'b', 'x']], columns: [{ type: 'hidden' }, {}, { type: 'dropdown', source: ['x', 'typed'] }] }],
            oneditordetach: (instance, cell, x, y) => {
                detached.push([x, y]);
                return undefined;
            },
        })[0];
        worksheet.setMerge('A1', 3, 1);
        open(worksheet, 'A1', 'typed');

        worksheet.hideColumn(1);

        expect(detached).to.eql([[0, 0]]);
        expect(worksheet.editor.isOpen()).to.equal(false);
        expect([worksheet.getValue('A1'), worksheet.getCell('A1').textContent]).to.eql(['typed', 'typed']);
    });
});

describe('The close of an editor', () => {
    const tick = () => new Promise((resolve) => setTimeout(resolve));

    const unchanged: [string, Jspreadsheet.Column, Jspreadsheet.CellValue][] = [
        ['html', { type: 'html' }, 'a & b <br>'],
        ['a date in another format', { type: 'calendar', options: { format: 'DD/MM/YYYY' } }, '05/03/2024'],
        ['a date with a time in a column without the time', { type: 'calendar' }, '2024-03-05 10:11:12'],
        ['a text with a carriage return', {}, 'a\r\nb'],
        ['a boolean', {}, true],
    ];
    for (const [name, column, value] of unchanged) {
        it(`keeps the value of the cell when the user changed nothing: ${name}`, () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: [[value]], columns: [column] }] })[0];
            const cell = worksheet.getCell('A1') as HTMLTableCellElement;
            worksheet.openEditor(cell);
            worksheet.closeEditor(cell, true);
            expect(worksheet.getData()).to.eql([[value]]);
            expect(worksheet.history.canUndo()).to.equal(false);
        });
    }

    describe('the calendar', () => {
        function open(value: string, options: object) {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: [[value]], columns: [{ type: 'calendar', options }] }] })[0];
            const cell = worksheet.getCell('A1') as HTMLTableCellElement;
            worksheet.openEditor(cell);
            return { worksheet, cell, shown: (cell.children[0] as HTMLInputElement).value };
        }
        const withToday = { today: true, time: true, format: 'YYYY-MM-DD HH24:MI' };

        for (const how of ['Enter', 'Done', 'closeEditor'] as const) {
            it(`saves the day of today that it opened with: ${how}`, () => {
                const { worksheet, cell, shown } = open('', withToday);
                if (how === 'Enter') {
                    cell.children[0].dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
                } else if (how === 'Done') {
                    cell.querySelector<HTMLButtonElement>('.jcalendar-confirm')!.click();
                } else {
                    worksheet.closeEditor(cell, true);
                }
                expect(worksheet.editor.isOpen()).to.equal(false);
                expect(shown).to.match(/^\d{4}-\d\d-\d\d \d\d:\d\d$/);
                expect(worksheet.getValue('A1')).to.match(new RegExp(`^${shown}`));
            });
        }

        it('keeps a value that the empty cell got while the calendar was open', () => {
            const { worksheet, cell } = open('', withToday);
            worksheet.setValue('A1', '2024-06-07');
            worksheet.closeEditor(cell, true);
            expect(worksheet.getValue('A1')).to.equal('2024-06-07');
        });

        it('removes a text that is not a date when the user types a date and removes it, and keeps it for Enter without a text', () => {
            for (const typed of [false, true]) {
                const { worksheet, cell } = open('unknown', { format: 'YYYY-MM-DD', readonly: false });
                const input = cell.children[0] as HTMLInputElement;
                for (const text of typed ? ['2024-03-05', ''] : []) {
                    input.value = text;
                    input.dispatchEvent(new Event('input', { bubbles: true }));
                }
                input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
                expect(worksheet.editor.isOpen()).to.equal(false);
                expect(worksheet.getValue('A1')).to.equal(typed ? '' : 'unknown');
                root.innerHTML = '';
            }
        });

        for (const value of ['31.12.2024', '=B1', '2024-03-05']) {
            it(`removes ${value} with the button Reset`, () => {
                const { worksheet, cell } = open(value, { format: 'YYYY-MM-DD' });
                cell.querySelector<HTMLButtonElement>('.jcalendar-reset')!.click();
                expect(worksheet.editor.isOpen()).to.equal(false);
                expect(worksheet.getValue('A1')).to.equal('');
            });
        }
    });

    it('sorts the row of an open editor by the text of its cell', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['c'], ['a'], ['b']] }] })[0];
        worksheet.openEditor(worksheet.getCell('A2') as HTMLTableCellElement);
        worksheet.orderBy(0, 0);
        expect(worksheet.getData()).to.eql([['a'], ['b'], ['c']]);
        worksheet.setValue('A1', 'd');
        worksheet.orderBy(0, 0);
        expect(worksheet.getData()).to.eql([['b'], ['c'], ['d']]);
    });

    it('sorts the row of an open editor by the shown text of a new value', () => {
        const source = [
            { id: 1, name: 'Zed' },
            { id: 2, name: 'Mid' },
            { id: 3, name: 'Alp' },
        ];
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        [2, 'x'],
                        [3, 'y'],
                        [2, 'z'],
                    ],
                    columns: [{ type: 'dropdown', source }, { render: (cell) => (cell.textContent += '!') }],
                },
            ],
        })[0];
        worksheet.openEditor(worksheet.getCell('A2') as HTMLTableCellElement);
        worksheet.setValue('A2', 1);
        worksheet.orderBy(0, 0);
        expect(worksheet.getColumnData(0)).to.eql([2, 2, 1]);
        worksheet.openEditor(worksheet.getCell('B1') as HTMLTableCellElement);
        worksheet.setValue('B1', 'zz');
        worksheet.orderBy(1, 0);
        expect(worksheet.getColumnData(1)).to.eql(['y', 'z', 'zz']);
    });

    it('saves the date that onopen of the calendar sets', () => {
        // The typings do not have the hooks of the calendar
        const options: object = { onopen: (element: HTMLElement, calendar: { setValue: (date: string) => void }) => calendar.setValue('2024-06-07') };
        for (const value of ['2024-03-05', '']) {
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: [[value]], columns: [{ type: 'calendar', options }] }],
            })[0];
            const cell = worksheet.getCell('A1') as HTMLTableCellElement;
            worksheet.openEditor(cell);
            worksheet.closeEditor(cell, true);
            expect(worksheet.getValue('A1')).to.match(/^2024-06-07/);
        }
    });

    it('stays open when closeEditor of a custom type throws, and can close later', () => {
        const type = {
            openEditor: (cell: HTMLElement) => {
                cell.innerHTML = '<input>';
            },
            closeEditor: (cell: HTMLElement) => JSON.parse((cell.children[0] as HTMLInputElement).value) as string,
        };
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a']], columns: [{ type }] }] })[0];
        const cell = worksheet.getCell('A1') as HTMLTableCellElement;
        worksheet.openEditor(cell);
        (cell.children[0] as HTMLInputElement).value = '"b';
        expect(() => worksheet.closeEditor(cell, true)).to.throw(SyntaxError);
        expect(worksheet.editor.isOpen()).to.equal(true);
        (cell.children[0] as HTMLInputElement).value = '"b"';
        worksheet.closeEditor(cell, true);
        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(worksheet.getValue('A1')).to.equal('b');
    });

    it('moves the tab stop from a hidden row when oneditordetach throws', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a'], ['b']] }],
            oneditordetach: () => {
                throw new Error('handler');
            },
        })[0];
        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        worksheet.openEditor(worksheet.getCell('A2') as HTMLTableCellElement);
        expect(() => worksheet.hideRow(1)).to.throw('handler');
        expect(worksheet.getCell('A1').tabIndex).to.equal(0);
    });

    describe('the key that closes it', () => {
        for (const type of ['text', 'calendar', 'dropdown'] as const) {
            for (const [key, which] of [
                ['Enter', 13],
                ['Tab', 9],
            ] as const) {
                it(`does not go to an editor that a handler opens: ${key} in a ${type} editor`, async () => {
                    const worksheet = jspreadsheet(root, {
                        worksheets: [
                            {
                                data: [
                                    ['', 'b'],
                                    ['', 'd'],
                                ],
                                columns: [{ type, source: ['x'] }, {}],
                            },
                        ],
                        oneditionend: (instance, cell, x) => {
                            if (Number(x) === 0) {
                                instance.openEditor(instance.getCell('B2')!);
                            }
                        },
                    })[0];
                    await tick();
                    const press = () => {
                        const event = new window.KeyboardEvent('keydown', { key, keyCode: which, which, bubbles: true, cancelable: true } as KeyboardEventInit);
                        document.activeElement!.dispatchEvent(event);
                        return event.defaultPrevented;
                    };
                    const cell = worksheet.getCell('A1') as HTMLTableCellElement;
                    cell.dispatchEvent(new window.MouseEvent('mousedown', { bubbles: true, cancelable: true, buttons: 1, which: 1 }));
                    document.body.dispatchEvent(new window.MouseEvent('mouseup', { bubbles: true }));
                    worksheet.openEditor(cell);
                    cell.querySelector<HTMLElement>('textarea, input')!.focus();
                    // The browser does not add a line break or move the focus
                    expect(press()).to.equal(true);
                    expect(worksheet.editor.cell).to.equal(worksheet.getCell('B2'));
                    expect(worksheet.selection.range).to.eql([0, 0, 0, 0]);
                    press();
                    expect(worksheet.editor.isOpen()).to.equal(false);
                    expect(worksheet.getValue('B2')).to.equal('d');
                });
            }
        }
    });

    it('opens one editor when a handler of the save opens one during an openEditor', () => {
        const ended: string[] = [];
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a', 'b', 'c']] }],
            oneditionend: (instance, cell, x, y, value) => {
                ended.push(`${value}`);
                if (value === 'bad') {
                    instance.openEditor(cell as HTMLTableCellElement);
                }
            },
        })[0];
        const [first, second] = ['A1', 'B1'].map((name) => worksheet.getCell(name) as HTMLTableCellElement);
        worksheet.openEditor(first);
        (first.children[0] as HTMLTextAreaElement).value = 'bad';
        worksheet.openEditor(second);
        // The editor of the handler stays
        expect(worksheet.editor.cell).to.equal(first);
        expect(root.querySelectorAll('td.editor').length).to.equal(1);
        (first.children[0] as HTMLTextAreaElement).value = 'good';
        worksheet.openEditor(second);
        expect(worksheet.editor.cell).to.equal(second);
        expect(root.querySelectorAll('td.editor').length).to.equal(1);
        expect(ended).to.eql(['bad', 'good']);
    });

    it('opens the editor of the cell where a handler of the save moved it, and none for a deleted cell', () => {
        for (const [change, opened] of [
            [(worksheet: Worksheet) => worksheet.insertRow(1, 0, true), 'A3'],
            [(worksheet: Worksheet) => worksheet.deleteRow(1), null],
        ] as const) {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a'], ['b']] }], onchange: (instance) => change(instance as Worksheet) })[0];
            const [first, second] = ['A1', 'A2'].map((name) => worksheet.getCell(name) as HTMLTableCellElement);
            worksheet.openEditor(first);
            (first.children[0] as HTMLTextAreaElement).value = 'typed';
            worksheet.openEditor(second);
            expect(worksheet.editor.cell).to.equal(opened && worksheet.getCell(opened));
            if (opened) {
                (second.children[0] as HTMLTextAreaElement).value = 'next';
                worksheet.closeEditor(second, false);
            }
            expect(root.querySelectorAll('td.editor').length).to.equal(0);
            root.innerHTML = '';
        }
    });

    for (const [name, change, opened] of [
        ['opens another editor', (worksheet: Worksheet) => worksheet.openEditor(worksheet.getCell('B1') as HTMLTableCellElement), 'B1'],
        ['inserts a row', (worksheet: Worksheet) => worksheet.insertRow(1, 0, true), 'A3'],
        ['moves the row', (worksheet: Worksheet) => worksheet.moveRow(1, 0), 'A1'],
        ['deletes the row', (worksheet: Worksheet) => worksheet.deleteRow(1), null],
        ['gives new data', (worksheet: Worksheet) => worksheet.setData([['x'], ['y']]), null],
    ] as const) {
        it(`opens one editor or none when an oneditionstart handler ${name}`, () => {
            let armed = true;
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            ['a', 'b'],
                            ['c', 'd'],
                        ],
                    },
                ],
                oneditionstart: (instance) => {
                    if (armed) {
                        armed = false;
                        change(instance as Worksheet);
                    }
                },
            })[0];
            const before = worksheet.getData();
            worksheet.openEditor(worksheet.getCell('A2') as HTMLTableCellElement);
            const { cell } = worksheet.editor;
            expect(cell).to.equal(opened && worksheet.getCell(opened));
            expect(root.querySelectorAll('td.editor').length).to.equal(cell ? 1 : 0);
            if (cell) {
                const text = name === 'opens another editor' ? 'b' : 'c';
                expect((cell.children[0] as HTMLTextAreaElement).value).to.equal(text);
                worksheet.closeEditor(cell, true);
                expect(cell.textContent).to.equal(text);
            }
            expect(worksheet.editor.isOpen()).to.equal(false);
            if (name === 'opens another editor') {
                expect(worksheet.getData()).to.eql(before);
            }
        });
    }

    for (const type of ['text', 'dropdown', 'calendar', 'color'] as const) {
        for (const input of ['mouse', 'touch'] as const) {
            it(`keeps the editor that a handler opens after a press with the ${input} that closed the editor of a ${type} cell`, async () => {
                let ends = 0;
                const worksheet = jspreadsheet(root, {
                    worksheets: [{ data: [['', 'b', 'c']], columns: [{ type, source: ['x', 'y'], options: { today: true } }, {}, {}] }],
                    oneditionend: (instance) => {
                        if (!ends++) {
                            instance.openEditor(instance.getCell('B1')!);
                        }
                    },
                })[0];
                await tick();
                const press = (name: string) => {
                    const cell = worksheet.getCell(name)!;
                    if (input === 'touch') {
                        cell.dispatchEvent(new window.Event('touchstart', { bubbles: true }));
                        cell.dispatchEvent(new window.Event('touchend', { bubbles: true }));
                    }
                    const event = new window.MouseEvent('mousedown', { bubbles: true, cancelable: true, buttons: 1, which: 1 } as MouseEventInit);
                    cell.dispatchEvent(event);
                    document.body.dispatchEvent(new window.MouseEvent('mouseup', { bubbles: true }));
                    return event.defaultPrevented;
                };
                press('A1');
                worksheet.openEditor(worksheet.getCell('A1') as HTMLTableCellElement);
                expect(press('C1')).to.equal(true);
                expect(ends).to.equal(1);
                expect(worksheet.editor.cell).to.equal(worksheet.getCell('B1'));
                expect(worksheet.selection.range).to.eql([0, 0, 0, 0]);
                expect(press('C1')).to.equal(false);
                expect(worksheet.editor.isOpen()).to.equal(false);
                expect(worksheet.selection.range).to.eql([2, 0, 2, 0]);
            });
        }
    }

    for (const type of ['dropdown', 'calendar', 'color'] as const) {
        it(`keeps the editor of a ${type} cell that a handler opens during a tap`, async () => {
            let ends = 0;
            const column: Jspreadsheet.Column = { type, source: ['x', 'y'] };
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: [['', '', 'c']], columns: [column, column, {}] }],
                oneditionend: (instance) => {
                    if (!ends++) {
                        instance.openEditor(instance.getCell('B1')!);
                    }
                },
            })[0];
            await tick();
            const tap = (element: HTMLElement) => {
                element.dispatchEvent(new window.Event('touchstart', { bubbles: true }));
                element.dispatchEvent(new window.Event('touchend', { bubbles: true }));
                element.dispatchEvent(new window.MouseEvent('mousedown', { bubbles: true, cancelable: true, buttons: 1 }));
                element.dispatchEvent(new window.MouseEvent('mouseup', { bubbles: true }));
            };
            tap(worksheet.getCell('A1')!);
            worksheet.openEditor(worksheet.getCell('A1') as HTMLTableCellElement);
            tap(worksheet.getCell('C1')!);
            expect(worksheet.editor.cell).to.equal(worksheet.getCell('B1'));
            expect(worksheet.editor.isOpen()).to.equal(true);
            tap(worksheet.getCell('C1')!);
            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(ends).to.equal(2);
        });

        for (const input of ['mousedown', 'touchstart'] as const) {
            it(`selects the cell of a ${input} that saves a ${type} with a handler that calls setData`, async () => {
                const worksheet = jspreadsheet(root, {
                    worksheets: [{ data: [['', 'b', 'c']], columns: [{ type, source: ['x', 'y'], options: { today: true } }, {}, {}] }],
                    oneditionend: (instance) => instance.setData(instance.getData()),
                })[0];
                await tick();
                worksheet.updateSelectionFromCoords(0, 0, 0, 0);
                worksheet.openEditor(worksheet.getCell('A1') as HTMLTableCellElement);
                const event = new window.MouseEvent(input, { bubbles: true, cancelable: true, buttons: 1 });
                worksheet.getCell('C1')!.dispatchEvent(event);
                document.body.dispatchEvent(new window.MouseEvent('mouseup', { bubbles: true }));
                document.body.dispatchEvent(new window.Event('touchend', { bubbles: true }));
                expect(jspreadsheet.current).to.equal(worksheet);
                expect(worksheet.getSelection()).to.eql([2, 0, 2, 0]);
            });
        }
    }

    for (const [name, change, show] of [
        ['hidden', (worksheet: Worksheet) => worksheet.hideRow(1), undefined],
        ['deleted', (worksheet: Worksheet) => worksheet.deleteRow(1), undefined],
        ['deleted with its column', (worksheet: Worksheet) => worksheet.deleteColumn(0, 2), undefined],
        ['removed by a search', (worksheet: Worksheet) => worksheet.search('5'), undefined],
        ['on another page', (worksheet: Worksheet) => worksheet.page(1), 2],
    ] as const) {
        it(`opens no editor in a cell that is ${name}`, () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: ['3', '4', '5'].map((value) => [value, 'x', 'y']), pagination: show, search: true }],
                confirm: () => true,
                oneditionend: (instance, cell, x, y) => void (Number(x) === 0 && instance.openEditor(instance.getCellFromCoords(1, Number(y))!)),
            })[0];
            const next = worksheet.getCell('B2') as HTMLTableCellElement;
            worksheet.openEditor(worksheet.getCell('A2') as HTMLTableCellElement);
            change(worksheet);
            expect(worksheet.editor.isOpen()).to.equal(false);
            worksheet.openEditor(next);
            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(next.querySelector('textarea')).to.equal(null);
        });
    }

    for (const type of ['text', 'dropdown', 'calendar', 'color', 'html', 'image'] as const) {
        for (const [name, handle] of [
            ['opens another editor', (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.openEditor(worksheet.getCell('B1')!)],
            ['closes the editor', (worksheet: Jspreadsheet.WorksheetInstance, cell: HTMLTableCellElement) => worksheet.closeEditor(cell, true)],
            [
                'throws an error',
                () => {
                    throw new Error('handler');
                },
            ],
        ] as const) {
            it(`keeps the value of a ${type} cell when an oncreateeditor handler ${name}`, () => {
                let armed = true;
                const value = type === 'image' ? 'data:image/gif;base64,R0lGODlhAQABAAAAACw=' : 'x';
                const worksheet = jspreadsheet(root, {
                    worksheets: [{ data: [[value, 'b']], columns: [{ type, source: ['x', 'y'] }, {}] }],
                    oncreateeditor: (instance, cell) => {
                        if (armed) {
                            armed = false;
                            handle(instance, cell);
                        }
                    },
                })[0];
                const html = worksheet.getCell('A1')!.innerHTML;
                const open = () => worksheet.openEditor(worksheet.getCell('A1') as HTMLTableCellElement);
                if (name === 'throws an error') {
                    expect(open).to.throw('handler');
                } else {
                    open();
                }
                expect(worksheet.editor.cell).to.equal(name === 'opens another editor' ? worksheet.getCell('B1') : null);
                expect(worksheet.getCell('A1')!.innerHTML).to.equal(html);
                expect(worksheet.getData()).to.eql([[value, 'b']]);
                expect(worksheet.history.records).to.eql([]);
            });
        }
    }

    for (const [name, event, leave] of [
        ['destroys the spreadsheet at oneditionstart', 'oneditionstart', () => jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement)],
        [
            'destroys the spreadsheet at oneditionend of another editor',
            'oneditionend',
            () => jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement),
        ],
        ['deletes the worksheet at oneditionstart', 'oneditionstart', (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.deleteWorksheet(0)],
    ] as const) {
        it(`does not open when a handler ${name} (issue #342)`, () => {
            const [worksheet] = jspreadsheet(root, {
                tabs: true,
                worksheets: [{ data: [['a', 'b']] }, { data: [['c']] }],
                [event]: (instance: Jspreadsheet.WorksheetInstance, cell: HTMLTableCellElement, x: number) => {
                    if (event === 'oneditionstart' || Number(x) === 1) {
                        leave(instance);
                    }
                },
            });
            const cell = worksheet.getCell('A1')!;
            if (event === 'oneditionend') {
                worksheet.openEditor(worksheet.getCell('B1')!);
            }
            worksheet.openEditor(cell);
            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(cell.innerHTML).to.equal('a');
        });
    }

    for (const type of ['text', 'dropdown', 'calendar', 'color', 'html'] as const) {
        for (const [name, leave] of [
            ['destroys the spreadsheet', () => jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement)],
            ['deletes the worksheet', (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.deleteWorksheet(0)],
        ] as const) {
            it(`closes the editor of a ${type} cell when an oncreateeditor handler ${name}`, () => {
                let ends = 0;
                const [worksheet] = jspreadsheet(root, {
                    tabs: true,
                    worksheets: [{ data: [['x', 'b']], columns: [{ type, source: ['x', 'y'] }, {}] }, { data: [['c']] }],
                    oncreateeditor: (instance) => void leave(instance),
                    oneditionend: () => void ends++,
                });
                const cell = worksheet.getCell('A1')!;
                const before = cell.innerHTML;
                worksheet.openEditor(cell);
                expect(worksheet.editor.isOpen()).to.equal(false);
                expect(cell.innerHTML).to.equal(before);
                expect(ends).to.equal(0);
            });
        }
    }

    it('keeps the cell of an editor that a handler opens out of the tab order', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: [['a', 'b']] }],
            oneditionend: (instance, cell, x) => void (Number(x) === 1 && instance.openEditor(instance.getCell('A1')!)),
        });
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.openEditor(worksheet.getCell('B1')!);
        worksheet.closeEditor(worksheet.getCell('B1')!, true);
        expect(worksheet.editor.cell).to.equal(worksheet.getCell('A1'));
        expect(worksheet.getCell('A1')!.hasAttribute('tabindex')).to.equal(false);
        worksheet.closeEditor(worksheet.getCell('A1')!, true);
        expect(worksheet.getCell('A1')!.tabIndex).to.equal(0);
    });

    it('gives the focus to the cell below when Enter closes the editor after a selection from code', async () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['a', 'b'],
                        ['c', 'd'],
                    ],
                },
            ],
        });
        await tick();
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.openEditor(worksheet.getCell('B1')!);
        worksheet.element.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter', bubbles: true, keyCode: 13, which: 13 } as KeyboardEventInit));
        await tick();
        expect(worksheet.getSelection()).to.eql([0, 1, 0, 1]);
        expect(document.activeElement).to.equal(worksheet.getCell('A2'));
    });

    it('gives the focus to the table when the row source mode took the selected cell out of the window', async () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ rowSource: { count: 2000, row: (y) => [`a${y}`, `b${y}`] }, columns: [{}, {}], tableOverflow: true }],
        });
        await tick();
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.scrollToRow(1500);
        const cell = worksheet.getCellFromCoords(0, 1500)!;
        worksheet.openEditor(cell);
        worksheet.closeEditor(cell, false);
        await tick();
        expect(document.activeElement).to.equal(worksheet.table);
        worksheet.element.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'ArrowDown', bubbles: true, keyCode: 40, which: 40 } as KeyboardEventInit));
        expect(document.activeElement).to.equal(worksheet.getCellFromCoords(0, 1));
    });

    it('keeps the focus in the grid when the row goes after the editor closed', async () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['a'], ['b'], ['c']] }] });
        await tick();
        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        worksheet.openEditor(worksheet.getCell('A2')!);
        worksheet.closeEditor(worksheet.getCell('A2')!, false);
        await tick();
        expect(document.activeElement).to.equal(worksheet.getCell('A2'));
        worksheet.deleteRow(1);
        expect(document.activeElement?.tagName).to.equal('TD');
        expect((document.activeElement as HTMLElement).tabIndex).to.equal(0);
    });

    for (const [name, leave] of [
        ['destroys the spreadsheet', () => jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement)],
        ['deletes the worksheet', (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.deleteWorksheet(0)],
    ] as const) {
        it(`closes a custom editor when an oncreateeditor handler ${name}`, () => {
            const type: Jspreadsheet.CustomEditor = {
                createCell: (cell, value) => {
                    cell.textContent = `${value}`;
                    return cell;
                },
                openEditor: (cell) => void (cell.innerHTML = '<input>'),
            };
            const [worksheet] = jspreadsheet(root, {
                tabs: true,
                worksheets: [{ data: [['a']], columns: [{ type }] }, { data: [['c']] }],
                oncreateeditor: (instance) => void leave(instance),
            });
            const cell = worksheet.getCell('A1')!;
            worksheet.openEditor(cell);
            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(cell.innerHTML).to.equal('a');
        });
    }

    it('gives the focus to the selected cell when Escape closes the editor of another one (issue #343)', async () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['a', 'b']] }] });
        await tick();
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        const cell = worksheet.getCell('B1')!;
        worksheet.openEditor(cell);
        worksheet.element.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Escape', bubbles: true, keyCode: 27, which: 27 } as KeyboardEventInit));
        await tick();
        expect(document.activeElement).to.equal(worksheet.getCell('A1'));
        expect(cell.tabIndex).to.equal(-1);
    });

    it('closes an open picker without an event when the spreadsheet is destroyed', async () => {
        let ends = 0;
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['x']], columns: [{ type: 'dropdown', source: ['x'] }] }], oneditionend: () => ends++ });
        worksheet.openEditor(worksheet.getCell('A1') as HTMLTableCellElement);
        await tick();
        jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement);
        expect(worksheet.editor.isOpen()).to.equal(false);
        document.body.dispatchEvent(new window.MouseEvent('mousedown', { bubbles: true }));
        expect(ends).to.equal(0);
    });

    it('leaves the save of a text editor to its blur when the spreadsheet is destroyed', () => {
        const saved: unknown[] = [];
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['x']] }], onchange: (instance, cell, x, y, value) => saved.push(value) });
        const cell = worksheet.getCell('A1') as HTMLTableCellElement;
        worksheet.openEditor(cell);
        const input = cell.querySelector('input, textarea') as HTMLInputElement;
        input.value = 'typed';
        jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement);
        // The browser sends the event when the input leaves the page
        input.dispatchEvent(new window.FocusEvent('blur'));
        expect(saved).to.eql(['typed']);
    });

    it('destroys a spreadsheet with an open custom editor that refuses its value', () => {
        const type: Jspreadsheet.CustomEditor = {
            createCell: (cell) => cell,
            updateCell: (cell, value) => value,
            openEditor: (cell) => void (cell.innerHTML = '<input>'),
            closeEditor: () => {
                throw new Error('Not a number');
            },
        };
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['1']], columns: [{ type }] }] });
        worksheet.openEditor(worksheet.getCell('A1') as HTMLTableCellElement);
        jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement);
        expect(root.innerHTML).to.equal('');
        expect(jspreadsheet.spreadsheet).not.to.include(worksheet.parent);
    });

    it('keeps the editor that a handler opens after a press on another cell', async () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a', 'b', 'c']] }],
            oneditionend: (instance, cell, x) => {
                if (Number(x) === 0) {
                    instance.openEditor(instance.getCell('B1')!);
                }
            },
        })[0];
        await tick();
        const press = (name: string) => {
            const event = new window.MouseEvent('mousedown', { bubbles: true, cancelable: true, buttons: 1, which: 1 } as MouseEventInit);
            worksheet.getCell(name)!.dispatchEvent(event);
            document.body.dispatchEvent(new window.MouseEvent('mouseup', { bubbles: true }));
            return event.defaultPrevented;
        };
        press('A1');
        worksheet.openEditor(worksheet.getCell('A1') as HTMLTableCellElement);
        // The browser does not move the focus out of the new editor
        expect(press('C1')).to.equal(true);
        expect(worksheet.editor.cell).to.equal(worksheet.getCell('B1'));
        expect(press('C1')).to.equal(false);
        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(worksheet.selection.range).to.eql([2, 0, 2, 0]);
    });

    for (const [name, change] of [
        ['deletes the row of', (worksheet: Worksheet) => worksheet.deleteRow(1)],
        ['hides the column of', (worksheet: Worksheet) => worksheet.hideColumn(0)],
        ['gives new data instead of', (worksheet: Worksheet) => worksheet.setData([['x', 'y'], ['z']])],
    ] as const) {
        it(`gives the focus to another cell when a handler of the save ${name} the cell`, async () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: [['a', 'b'], ['c', 'd'], ['e']] }],
                onchange: (instance) => change(instance as Worksheet),
            })[0];
            await tick();
            const cell = worksheet.getCell('A2') as HTMLTableCellElement;
            cell.dispatchEvent(new window.MouseEvent('mousedown', { bubbles: true, cancelable: true, buttons: 1, which: 1 } as MouseEventInit));
            document.body.dispatchEvent(new window.MouseEvent('mouseup', { bubbles: true }));
            worksheet.openEditor(cell);
            (cell.children[0] as HTMLTextAreaElement).value = 'typed';
            worksheet.closeEditor(cell, true);
            await tick();
            expect(worksheet.tbody.querySelectorAll('td[tabindex="0"]').length).to.equal(1);
            expect(document.activeElement).to.equal(worksheet.tbody.querySelector('td[tabindex="0"]'));
        });
    }

    it('leaves the focus to an input outside the grid when a handler of the save hides the cell', async () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a'], ['b']] }],
            onchange: (instance) => instance.hideRow(1),
        })[0];
        await tick();
        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        const cell = worksheet.getCell('A2') as HTMLTableCellElement;
        worksheet.openEditor(cell);
        (cell.children[0] as HTMLTextAreaElement).value = 'typed';
        const input = document.createElement('input');
        document.body.appendChild(input);
        const focused: (EventTarget | null)[] = [];
        document.addEventListener('focusin', ({ target }) => focused.push(target), { once: true });
        input.focus();
        await tick();
        expect(worksheet.getValue('A2')).to.equal('typed');
        expect(focused).to.eql([input]);
        expect(document.activeElement).to.equal(input);
        expect(worksheet.getCell('A1').tabIndex).to.equal(0);
        input.remove();
    });

    for (const [name, methods] of [
        ['no closeEditor', {}],
        ['a closeEditor that gives its value', { closeEditor: (cell: HTMLElement) => (cell.children[0] as HTMLInputElement).value }],
    ] as const) {
        for (const save of [true, false]) {
            it(`closes a custom editor with ${name} that saves with setValue at its blur, ${save ? 'with' : 'without'} a save`, () => {
                const ended: unknown[] = [];
                const type: Jspreadsheet.CustomEditor = {
                    createCell: (cell, value) => {
                        cell.textContent = String(value);
                        return cell;
                    },
                    updateCell: (cell, value) => {
                        cell.textContent = String(value);
                        return undefined;
                    },
                    openEditor: (cell, value, x, y, instance) => {
                        const input = document.createElement('input');
                        input.value = String(value);
                        cell.replaceChildren(input);
                        input.onblur = () => {
                            instance.setValue(cell as HTMLTableCellElement, input.value);
                            instance.closeEditor(cell as HTMLTableCellElement, true);
                        };
                        input.focus();
                    },
                    ...methods,
                };
                const worksheet = jspreadsheet(root, {
                    worksheets: [{ data: [['a'], ['b']], columns: [{ type }] }],
                    oneditionend: (instance, cell, x, y, value) => ended.push(value),
                })[0];
                const cell = worksheet.getCell('A1') as HTMLTableCellElement;
                worksheet.openEditor(cell);
                (cell.children[0] as HTMLInputElement).value = 'typed';
                worksheet.closeEditor(cell, save);
                expect(worksheet.editor.isOpen()).to.equal(false);
                expect(worksheet.getValue('A1')).to.equal('typed');
                expect(cell.textContent).to.equal('typed');
                expect(ended).to.eql([save ? 'typed' : undefined]);
            });
        }
    }

    it('keeps the editor that a handler of the save opens in the same cell after another one', () => {
        let count = 0;
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a'], ['b']] }],
            onchange: (instance) => {
                if (!count++) {
                    instance.openEditor(instance.getCell('A2')!);
                    instance.openEditor(instance.getCell('A1')!);
                }
            },
        })[0];
        const cell = worksheet.getCell('A1') as HTMLTableCellElement;
        worksheet.openEditor(cell);
        (cell.children[0] as HTMLTextAreaElement).value = 'typed';
        worksheet.closeEditor(cell, true);
        expect(worksheet.editor.cell).to.equal(cell);
        expect(cell.classList.contains('editor')).to.equal(true);
        worksheet.closeEditor(cell, true);
        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(cell.children.length).to.equal(0);
        expect(cell.textContent).to.equal('typed');
    });

    it('does not detach the editor during its save', () => {
        let detached = 0;
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a'], ['b']] }],
            onchange: (instance) => {
                instance.hideRow(1);
            },
            oneditordetach: () => {
                detached++;
            },
        })[0];
        const cell = worksheet.getCell('A2') as HTMLTableCellElement;
        worksheet.openEditor(cell);
        (cell.children[0] as HTMLTextAreaElement).value = 'typed';
        worksheet.closeEditor(cell, true);
        expect(detached).to.equal(0);
        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(worksheet.getValue('A2')).to.equal('typed');
    });

    it('lets oneditionend open another editor', () => {
        let next: HTMLTableCellElement | null = null;
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a', 'b']] }],
            oneditionend: (instance) => {
                const cell = next;
                next = null;
                if (cell) {
                    instance.openEditor(cell);
                }
            },
        })[0];
        const [first, second] = ['A1', 'B1'].map((name) => worksheet.getCell(name) as HTMLTableCellElement);
        worksheet.openEditor(first);
        next = second;
        worksheet.closeEditor(first, true);
        expect(worksheet.editor.cell).to.equal(second);
        expect(second.classList.contains('editor')).to.equal(true);

        // The same cell again
        next = second;
        (second.children[0] as HTMLTextAreaElement).value = 'typed';
        worksheet.closeEditor(second, true);
        expect(worksheet.editor.cell).to.equal(second);
        worksheet.closeEditor(second, true);
        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(worksheet.getData()).to.eql([['a', 'typed']]);
    });

    for (const [name, change, data] of [
        ['deletes the row', (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.deleteRow(0, 1), [['b']]],
        ['loads new data', (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.setData([['x'], ['y']]), [['x'], ['y']]],
        ['opens another editor', (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.openEditor(worksheet.getCell('A2')!), [['typed'], ['b']]],
    ] as const) {
        it(`closes when a handler of the save ${name}`, () => {
            const ended: unknown[] = [];
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: [['a'], ['b']] }],
                onchange: (instance) => change(instance),
                oneditionend: (instance, cell, x, y, value) => ended.push(value),
            })[0];
            const cell = worksheet.getCell('A1') as HTMLTableCellElement;
            worksheet.openEditor(cell);
            (cell.children[0] as HTMLTextAreaElement).value = 'typed';
            worksheet.closeEditor(cell, true);
            expect(worksheet.getData()).to.eql(data);
            expect(ended).to.eql(['typed']);
            expect(worksheet.editor.cell).to.equal(name === 'opens another editor' ? worksheet.getCell('A2') : null);
            expect(cell.classList.contains('editor')).to.equal(false);
        });
    }

    for (const event of ['onbeforechange', 'onchange'] as const) {
        for (const type of ['text', 'custom'] as const) {
            it(`closes the ${type} editor when ${event} throws`, () => {
                const custom = {
                    openEditor: (cell: HTMLElement) => {
                        cell.innerHTML = '<input>';
                    },
                    closeEditor: () => 'typed',
                    updateCell: (cell: HTMLElement, value: unknown) => {
                        cell.textContent = String(value);
                        return undefined;
                    },
                };
                const worksheet = jspreadsheet(root, {
                    worksheets: [{ data: [['a'], ['b']], columns: [{ type: type === 'custom' ? custom : 'text' }] }],
                    [event]: () => {
                        throw new Error('handler');
                    },
                })[0];
                const cell = worksheet.getCell('A1') as HTMLTableCellElement;
                worksheet.openEditor(cell);
                (cell.children[0] as HTMLInputElement).value = 'typed';
                expect(() => worksheet.closeEditor(cell, true)).to.throw('handler');
                expect(worksheet.editor.isOpen()).to.equal(false);
                expect(worksheet.tbody.querySelectorAll('td[tabindex="0"]').length).to.equal(1);
                expect(cell.className).to.not.contain('edit');
                expect(cell.textContent).to.equal(event === 'onchange' ? 'typed' : 'a');
                worksheet.openEditor(worksheet.getCell('A2') as HTMLTableCellElement);
                expect(worksheet.editor.cell).to.equal(worksheet.getCell('A2'));
            });
        }
    }

    it('opens the editor of a color cell with a number', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [[5]], columns: [{ type: 'color' }] }],
        })[0];
        const cell = worksheet.getCell('A1') as HTMLTableCellElement;
        worksheet.openEditor(cell);
        expect(worksheet.editor.cell).to.equal(cell);
        worksheet.closeEditor(cell, true);
        expect(worksheet.getData()).to.eql([[5]]);
    });

    for (const [name, hide] of [
        ['hideRow', (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.hideRow(1)],
        ['hideColumn', (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.hideColumn(1)],
        ['setWidth', (worksheet: Jspreadsheet.WorksheetInstance) => worksheet.setWidth(1, 0)],
    ] as const) {
        it(`gives the focus to a cell after ${name} hides the cell of the editor`, async () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            ['a', 'b'],
                            ['c', 'd'],
                        ],
                    },
                ],
            })[0];
            await tick();
            const cell = worksheet.getCell('B2') as HTMLTableCellElement;
            cell.dispatchEvent(new window.MouseEvent('mousedown', { bubbles: true, cancelable: true, buttons: 1, which: 1 }));
            document.body.dispatchEvent(new window.MouseEvent('mouseup', { bubbles: true }));
            worksheet.openEditor(cell);
            (cell.children[0] as HTMLTextAreaElement).focus();
            hide(worksheet);
            await tick();
            expect(worksheet.editor.isOpen()).to.equal(false);
            const active = document.activeElement as HTMLElement;
            expect(active.tagName).to.equal('TD');
            expect([active.tabIndex, active === cell]).to.eql([0, false]);
        });
    }

    for (const merge of ['setMerge', 'replaceMerges'] as const) {
        it(`closes the editor of a cell that ${merge} hides from above the window of the row source mode`, () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        columns: [{}, {}],
                        tableOverflow: true,
                        tableHeight: '200px',
                        rowSource: { count: 200, buffer: 10, row: (y) => [`a${y}`, `b${y}`] },
                    },
                ],
            })[0];
            worksheet.scrollToRow(100);
            const y = worksheet.rowWindow()![0];
            expect(y).to.be.greaterThan(60);
            const cell = worksheet.getCellFromCoords(0, y) as HTMLTableCellElement;
            worksheet.openEditor(cell);
            (cell.children[0] as HTMLTextAreaElement).value = 'typed';
            if (merge === 'setMerge') {
                worksheet.setMerge('A50', 2, 100);
            } else {
                worksheet.replaceMerges({ A50: [2, 100] });
            }
            expect(worksheet.editor.isOpen()).to.equal(false);
            expect(cell.textContent).to.equal('a49');
            expect(worksheet.getValueFromCoords(0, y)).to.equal(`a${y}`);
        });
    }

    it('closes the editor of a cell that a merged range with a frozen first row hides', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    columns: [{}, {}],
                    freezeRows: 2,
                    tableOverflow: true,
                    tableHeight: '200px',
                    rowSource: { count: 200, buffer: 10, row: (y) => [`a${y}`, `b${y}`] },
                },
            ],
        })[0];
        worksheet.scrollToRow(100);
        const y = worksheet.rowWindow()![0];
        const cell = worksheet.getCellFromCoords(0, y) as HTMLTableCellElement;
        worksheet.openEditor(cell);
        worksheet.setMerge('A2', 1, 199);
        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(cell.textContent).to.equal('');
        expect(worksheet.getValueFromCoords(0, y)).to.equal(`a${y}`);
    });
});
