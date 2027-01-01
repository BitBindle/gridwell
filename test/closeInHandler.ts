import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

type Handler = (worksheet: Jspreadsheet.WorksheetInstance) => void;

/** The texts of the rows that the table shows. */
function shown(worksheet: Worksheet) {
    return Array.from(worksheet.tbody.children as HTMLCollectionOf<HTMLElement>)
        .filter(({ style }) => style.display !== 'none')
        .map(({ children }) => children[1].textContent);
}

describe('A search or a filter with an open editor (issue #369)', () => {
    it('does not read the HTML of the editor', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a'], ['b'], ['h']], search: true }] })[0];
        worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
        worksheet.search('h');
        expect(worksheet.view.results).to.eql([2]);
    });

    it('finds the text that the edited cell shows', () => {
        const source = [
            { id: '1', name: 'Red' },
            { id: '2', name: 'Blue' },
        ];
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['1'], ['2']], columns: [{ type: 'dropdown', source }], search: true }] })[0];
        worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
        worksheet.search('red');
        expect(worksheet.view.results).to.eql([0]);
        worksheet.openEditor(worksheet.getCellFromCoords(0, 0));
        worksheet.search('red');
        expect(worksheet.view.results).to.eql([0]);
    });

    it('finds the value that the cell got while its editor was open', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a'], ['b']], search: true }] })[0];
        worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
        worksheet.setValue('A2', 'new');
        worksheet.search('b');
        expect(worksheet.view.results).to.eql([]);
        worksheet.search('new');
        expect(worksheet.view.results).to.eql([1]);
    });

    describe('during the events of the save', () => {
        const source = [
            { id: '1', name: 'Red' },
            { id: '2', name: 'Blue' },
        ];
        const custom: Jspreadsheet.CustomEditor = {
            createCell(cell, value) {
                cell.textContent = `L${value as string}`;
                return cell;
            },
            updateCell(cell, value) {
                cell.textContent = `L${value as string}`;
            },
            openEditor: (cell) => void cell.replaceChildren(document.createElement('input')),
            closeEditor: () => '88',
        };
        const cases: [name: string, column: Jspreadsheet.Column, values: [unknown, unknown], text: string][] = [
            ['dropdown', { type: 'dropdown', source }, ['2', '1'], 'red'],
            ['mask', { type: 'numeric', mask: '$ #,##0.00' }, [1000, 1234.5], '$ 1,234'],
            ['calendar', { type: 'calendar', options: { format: 'DD/MM/YYYY' } }, ['2024-01-02', '2024-05-09'], '09/05/2024'],
            ['render function', { render: (cell, value) => void (cell.textContent = `R${value as string}`) }, ['1', '77'], 'r77'],
            ['custom type', { type: custom }, ['1', '88'], 'l88'],
        ];
        for (const [name, column, [before, after], text] of cases) {
            it(`finds the new text of the edited cell: ${name}`, () => {
                let searches = false;
                const found: unknown[] = [];
                const worksheet = jspreadsheet(root, {
                    worksheets: [{ data: [[before], [before]] as Jspreadsheet.CellValue[][], columns: [column], search: true, filters: true }],
                    onchange(instance) {
                        if (searches) {
                            searches = false;
                            instance.search(text);
                            found.push(worksheet.view.results);
                        }
                    },
                })[0];
                worksheet.openEditor(worksheet.getCellFromCoords(0, 1));

                // While the editor is open, a value that the application sets
                worksheet.setValue('A2', after as Jspreadsheet.CellValue);
                worksheet.search(text);
                expect(worksheet.view.results).to.eql([1]);
                expect(worksheet.editor.isOpen()).to.equal(true);
                worksheet.search('');
                worksheet.setValue('A2', before as Jspreadsheet.CellValue);
                worksheet.closeEditor(worksheet.editor.cell!, false);

                worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
                const input = worksheet.editor.cell!.children[0] as HTMLInputElement &
                    Partial<Record<'dropdown' | 'calendar', { setValue(value: unknown): void }>>;
                const control = input.dropdown ?? input.calendar;
                if (control) {
                    control.setValue(after);
                } else {
                    input.value = `${after as string}`;
                }
                searches = true;
                worksheet.closeEditor(worksheet.editor.cell!, true);
                expect(worksheet.getValue('A2')).to.equal(after);
                expect(found).to.eql([[1]]);
            });
        }
    });

    it('gives the list of a filter the text of the edited cell', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a'], ['b']], columns: [{}], filters: true }] })[0];
        worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
        worksheet.openFilter(0);
        const items = Array.from(worksheet.filter!.querySelectorAll('.jdropdown-item')).map(({ textContent }) => textContent);
        expect(items).to.eql(['a', 'b']);
    });
});

describe('A search in a handler of the save while an action clears the search (issue #370)', () => {
    const cases: [name: string, action: Handler, results: number[], texts: string[]][] = [
        ['deleteRow', (w) => w.deleteRow(7, 1), [5], ['05']],
        ['deleteRow of the found row', (w) => w.deleteRow(5, 1), [], []],
        ['insertRow', (w) => w.insertRow(1, 0, true), [0, 6], ['', '05']],
        ['moveRow', (w) => w.moveRow(5, 1), [1], ['05']],
        ['resetSearch', (w) => w.resetSearch(), [5], ['05']],
    ];
    for (const filters of [false, true]) {
        for (const [name, action, results, texts] of cases) {
            it(`shows the result of the new search after ${name}${filters ? ' with the option filters' : ''}`, () => {
                let searches = false;
                const worksheet = jspreadsheet(root, {
                    confirm: () => true,
                    worksheets: [{ data: [0, 1, 2, 3, 4, 5, 6, 7, 8].map((y) => [`0${y}`]), columns: [{}], pagination: 3, search: true, filters }],
                    onchange(instance) {
                        if (searches) {
                            searches = false;
                            instance.search('05');
                        }
                    },
                })[0];
                worksheet.search('03');
                worksheet.openEditor(worksheet.getCellFromCoords(0, 3));
                (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
                searches = true;
                action(worksheet);
                expect(searches).to.equal(false);
                expect(worksheet.view.results).to.eql(results);
                expect(worksheet.searchInput.value).to.equal('05');
                expect(shown(worksheet)).to.eql(texts);

                // The search ends as any other
                worksheet.resetSearch();
                expect(worksheet.view.results).to.equal(null);
                expect(shown(worksheet).length).to.equal(3);
                const end = worksheet.getData();
                while (worksheet.history.canUndo()) {
                    worksheet.undo();
                }
                expect(worksheet.getColumnData(0)).to.eql(['00', '01', '02', '03', '04', '05', '06', '07', '08']);
                while (worksheet.history.canRedo()) {
                    worksheet.redo();
                }
                expect(worksheet.getData()).to.eql(end);
            });
        }
    }
});

describe('deleteColumn of all columns (issue #371)', () => {
    /** Delete columns, and collect the events and the messages. */
    function load(action: Handler, onbeforedeletecolumn = () => true) {
        const events: unknown[] = [];
        const worksheet = jspreadsheet(root, {
            confirm: () => true,
            worksheets: [
                {
                    data: [
                        ['a', 'b', 'c'],
                        ['d', 'e', 'f'],
                    ],
                },
            ],
            onbeforedeletecolumn(_, columns) {
                events.push(columns);
                return onbeforedeletecolumn();
            },
            ondeletecolumn: (_, columns) => void events.push(columns),
        })[0];
        const { error } = console;
        console.error = (text) => void events.push(text);
        try {
            action(worksheet);
        } finally {
            console.error = error;
        }
        return { worksheet, events };
    }
    const message = 'Jspreadsheet: It is not possible to delete the last column';

    it('keeps the last column, and gives the events the deleted ones', () => {
        const { worksheet, events } = load((instance) => instance.deleteColumn(0, 3));
        expect(worksheet.getData()).to.eql([['c'], ['f']]);
        expect(worksheet.headers.length).to.equal(1);
        expect(events).to.eql([[0, 1], message, [0, 1]]);
        worksheet.undo();
        expect(worksheet.getData()).to.eql([
            ['a', 'b', 'c'],
            ['d', 'e', 'f'],
        ]);
        worksheet.redo();
        expect(worksheet.getData()).to.eql([['c'], ['f']]);
    });

    it('keeps the last column of a selection of all columns', () => {
        const { worksheet } = load((instance) => {
            instance.selectAll();
            instance.deleteColumn();
        });
        expect(worksheet.getData()).to.eql([['c'], ['f']]);
    });

    it('logs nothing when onbeforedeletecolumn cancels', () => {
        const { worksheet, events } = load(
            (instance) => instance.deleteColumn(0, 9),
            () => false
        );
        expect(worksheet.headers.length).to.equal(3);
        expect(events).to.eql([[0, 1]]);
    });
});

describe('A custom editor whose closeEditor changes the rows or columns (issue #373)', () => {
    /** Open the custom editor of A3, which has a text of its own and runs the handler when it closes. */
    function load(handler: Handler, closes = true) {
        let runs = false;
        const ends: unknown[] = [];
        function run(instance: Jspreadsheet.WorksheetInstance) {
            if (runs) {
                runs = false;
                handler(instance);
            }
        }
        const type: Jspreadsheet.CustomEditor = {
            createCell(cell, value) {
                cell.textContent = `${value as string}`;
                return cell;
            },
            updateCell(cell, value) {
                cell.textContent = `${value as string}`;
            },
            openEditor(cell, value, x, y, instance) {
                const input = document.createElement('input');
                input.onblur = () => run(instance);
                cell.replaceChildren(input);
                input.focus();
            },
            ...(closes && {
                closeEditor(cell, save, x, y, instance) {
                    run(instance);
                    return 'E';
                },
            }),
        };
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: ['a', 'b', 'c', 'd'].map((text) => [text, text]), columns: [{ type }, { type }] }],
            oneditionend: (_, cell, x, y, value, save) => void ends.push([x, y, value, save]),
        })[0];
        const cell = worksheet.getCellFromCoords(0, 2);
        worksheet.openEditor(cell);
        runs = true;
        return { worksheet, cell, ends };
    }

    for (const [name, handler] of [
        ['row', (w) => w.deleteRow(2, 1)],
        ['column', (w) => w.deleteColumn(0, 1)],
    ] as [string, Handler][]) {
        for (const [how, closes, save] of [
            ['with a save', true, true],
            ['without a save', true, false],
            ['at the blur without closeEditor', false, true],
        ] as const) {
            it(`closes ${how} when its ${name} is deleted`, () => {
                const { worksheet, cell, ends } = load(handler, closes);
                worksheet.closeEditor(cell, save);
                expect(worksheet.editor.isOpen()).to.equal(false);
                expect(cell.isConnected).to.equal(false);
                expect(ends).to.eql([[0, 2, undefined, false]]);
                const end = worksheet.getData();
                expect(end.flat()).to.not.include('E');

                // The undo shows the cell without its editor
                worksheet.undo();
                expect(cell.textContent).to.equal('c');
                expect(cell.children.length).to.equal(0);
                expect(worksheet.history.canUndo()).to.equal(false);
                worksheet.redo();
                expect(worksheet.getData()).to.eql(end);
            });
        }
    }

    it('shows the new value of a deleted cell after the undo', () => {
        const { worksheet, cell } = load((instance) => {
            instance.setValue('A3', 'new');
            instance.deleteRow(2, 1);
        });
        worksheet.closeEditor(cell, true);
        worksheet.undo();
        expect(cell.textContent).to.equal('new');
        worksheet.undo();
        expect(cell.textContent).to.equal('c');
    });

    it('closes when it deletes its row and throws', () => {
        const { worksheet, cell } = load((instance) => {
            instance.deleteRow(2, 1);
            throw new Error('not valid');
        });
        expect(() => worksheet.closeEditor(cell, true)).to.throw('not valid');
        expect(worksheet.editor.isOpen()).to.equal(false);
        worksheet.undo();
        expect(cell.textContent).to.equal('c');
    });

    it('shows its value at the new place when a handler of the blur moves the cell, without a save', () => {
        const { worksheet, cell, ends } = load((instance) => {
            instance.setValue('A3', 'new');
            instance.moveRow(2, 0);
        }, false);
        worksheet.closeEditor(cell, false);
        expect(worksheet.getColumnData(0)).to.eql(['new', 'a', 'b', 'd']);
        expect(shown(worksheet)).to.eql(['new', 'a', 'b', 'd']);
        expect(ends).to.eql([[0, 0, undefined, false]]);
    });

    it('keeps the content of the cell when closeEditor opens another editor', () => {
        for (const save of [true, false]) {
            const { worksheet, cell } = load((instance) => {
                instance.setValue('A3', 'E');
                instance.openEditor(instance.getCellFromCoords(0, 0));
            });
            worksheet.closeEditor(cell, save);
            expect(cell.textContent).to.equal('E');
            expect(worksheet.editor.cell).to.equal(worksheet.getCellFromCoords(0, 0));
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
        }
    });

    it('saves in its cell when the cell moves', () => {
        const { worksheet, cell, ends } = load((instance) => {
            // The old place of the cell then has the value of the save
            instance.setValue('A2', 'E');
            instance.moveRow(1, 3);
        });
        worksheet.closeEditor(cell, true);
        expect(worksheet.getColumnData(0)).to.eql(['a', 'E', 'd', 'E']);
        expect(cell.textContent).to.equal('E');
        expect(ends).to.eql([[0, 1, 'E', true]]);
        worksheet.undo();
        expect(worksheet.getColumnData(0)).to.eql(['a', 'c', 'd', 'E']);
    });

    it('shows the value of its cell when closeEditor merges a range over it', () => {
        for (const save of [true, false]) {
            const { worksheet, cell } = load((instance) => void instance.setMerge('A2', 1, 2));
            worksheet.closeEditor(cell, save);
            worksheet.removeMerge('A2');
            expect(worksheet.getValue('A3')).to.equal('');
            expect(cell.textContent).to.equal('');
            expect(cell.children.length).to.equal(0);
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
        }
    });

    it('shows its value again when onbeforechange cancels the save or deletes the row', () => {
        for (const deletes of [false, true]) {
            const { worksheet, cell } = load(() => {});
            worksheet.parent.config.onbeforechange = (instance) => {
                worksheet.parent.config.onbeforechange = undefined;
                if (deletes) {
                    instance.deleteRow(2, 1);
                }
                return deletes ? undefined : false;
            };
            worksheet.closeEditor(cell, true);
            expect(cell.textContent).to.equal('c');
            expect(cell.children.length).to.equal(0);
            if (deletes) {
                worksheet.undo();
                expect(worksheet.getColumnData(0)).to.eql(['a', 'b', 'c', 'd']);
                expect(cell.textContent).to.equal('c');
            }
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
        }
    });

    it('keeps its content when closeEditor opens another editor and throws', () => {
        const { worksheet, cell } = load((instance) => {
            instance.openEditor(instance.getCellFromCoords(0, 0));
            throw new Error('handler');
        });
        expect(() => worksheet.closeEditor(cell, true)).to.throw('handler');
        expect(cell.textContent).to.equal('c');
        expect(cell.children.length).to.equal(0);
        expect(cell.classList.contains('jss_editing')).to.equal(false);
        expect(worksheet.editor.cell).to.equal(worksheet.getCellFromCoords(0, 0));
    });

    it('closes without a save in the row source mode when closeEditor scrolls the cell away', async () => {
        const ends: unknown[] = [];
        const type: Jspreadsheet.CustomEditor = {
            createCell(cell, value) {
                cell.textContent = `${value as string}`;
                return cell;
            },
            updateCell(cell, value) {
                cell.textContent = `${value as string}`;
            },
            openEditor: (cell) => void cell.replaceChildren(document.createElement('input')),
            closeEditor(cell, save, x, y, instance) {
                instance.scrollToRow(4000);
                return 'E';
            },
        };
        const worksheet = jspreadsheet(root, {
            worksheets: [{ rowSource: { count: 5000, row: (y) => [`${y}`] }, columns: [{ type }], tableOverflow: true, tableHeight: '200px' }],
            oneditionend: (_, cell, x, y, value, save) => void ends.push([x, y, value, save]),
        })[0];
        await new Promise((resolve) => setTimeout(resolve));
        worksheet.openEditor(worksheet.getCellFromCoords(0, 2));
        worksheet.closeEditor(worksheet.editor.cell!, true);
        expect(worksheet.records[2]).to.equal(undefined);
        expect(ends).to.eql([[0, 2, undefined, false]]);
        expect(worksheet.editor.isOpen()).to.equal(false);
    });

    it('shows its value again after a cancel in the row source mode', async () => {
        for (const puts of [false, true]) {
            const type: Jspreadsheet.CustomEditor = {
                createCell(cell, value) {
                    cell.textContent = `${value as string}`;
                    return cell;
                },
                openEditor: (cell) => void cell.replaceChildren(document.createElement('input')),
                closeEditor(cell) {
                    if (puts) {
                        cell.textContent = 'E';
                    }
                    return 'E';
                },
            };
            const worksheet = jspreadsheet(root, {
                worksheets: [{ rowSource: { count: 50, row: (y) => [`r${y}`] }, columns: [{ type }], tableOverflow: true }],
                onbeforechange: () => false,
            })[0];
            await new Promise((resolve) => setTimeout(resolve));
            const cell = worksheet.getCellFromCoords(0, 1);
            worksheet.openEditor(cell);
            worksheet.closeEditor(cell, true);
            expect(cell.innerHTML).to.equal('r1');
            expect(worksheet.getValue('A2')).to.equal('r1');
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
        }
    });

    it('keeps the elements that closeEditor puts back after a cancel, but resets an input', () => {
        for (const name of ['button', 'input']) {
            for (const save of [true, false]) {
                let clicks = 0;
                let nodes: ChildNode[] = [];
                const type: Jspreadsheet.CustomEditor = {
                    createCell(cell, value) {
                        const element = document.createElement(name);
                        element.title = value as string;
                        element.onclick = () => void clicks++;
                        cell.replaceChildren(element);
                        return cell;
                    },
                    openEditor(cell) {
                        nodes = Array.from(cell.childNodes);
                        cell.replaceChildren(document.createElement('textarea'));
                    },
                    closeEditor(cell) {
                        cell.replaceChildren(...nodes);
                        if (name === 'input') {
                            (nodes[0] as HTMLInputElement).value = 'E';
                        }
                        return 'E';
                    },
                };
                const worksheet = jspreadsheet(root, {
                    worksheets: [{ data: [['a'], ['b']], columns: [{ type }] }],
                    onbeforechange: () => false,
                })[0];
                const cell = worksheet.getCellFromCoords(0, 1);
                worksheet.openEditor(cell);
                worksheet.closeEditor(cell, save);
                const element = cell.children[0] as HTMLInputElement;
                element.click();
                expect(element.title).to.equal('b');
                expect(element.value).to.equal('');
                expect(clicks).to.equal(name === 'button' ? 1 : 0);
                jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
            }
        }
    });

    it('keeps what onbeforechange writes in the cell when it cancels the save', () => {
        const mark = () => Object.assign(document.createElement('i'), { textContent: '!' });
        for (const [write, html] of [
            [(cell) => cell.replaceChildren(mark()), '<i>!</i>'],
            [(cell) => cell.replaceChildren(), ''],
            [(cell) => cell.append(mark()), 'c<i>!</i>'],
            [(cell) => cell.prepend(mark()), '<i>!</i>c'],
        ] as [(cell: HTMLElement) => void, string][]) {
            const { worksheet, cell } = load(() => {});
            worksheet.parent.config.onbeforechange = (instance, element) => {
                write(element as HTMLElement);
                return false;
            };
            worksheet.closeEditor(cell, true);
            expect(cell.innerHTML).to.equal(html);
            expect(worksheet.getValue('A3')).to.equal('c');
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
        }
    });

    it('shows the saved value of a type without updateCell after an error of a handler', () => {
        const type: Jspreadsheet.CustomEditor = {
            createCell(cell, value) {
                cell.textContent = value as string;
                return cell;
            },
            openEditor: (cell) => void cell.replaceChildren(document.createElement('input')),
            closeEditor(cell) {
                cell.textContent = 'E';
                return 'E';
            },
        };
        for (const name of ['onbeforechange', 'onchange', 'onafterchanges', 'oneditionend'] as const) {
            for (const opens of [false, true]) {
                const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a'], ['b']], columns: [{ type }] }] })[0];
                const cell = worksheet.getCellFromCoords(0, 1);
                worksheet.openEditor(cell);
                worksheet.parent.config[name] = (instance: Jspreadsheet.WorksheetInstance) => {
                    if (opens) {
                        instance.openEditor(instance.getCellFromCoords(0, 0));
                    }
                    throw new Error('handler');
                };
                expect(() => worksheet.closeEditor(cell, true), name).to.throw('handler');
                expect(cell.textContent, name).to.equal(name === 'onbeforechange' ? 'b' : 'E');
                expect(worksheet.getValue('A2')).to.equal(cell.textContent);
                expect(cell.classList.contains('jss_editing')).to.equal(false);
                expect(worksheet.editor.isOpen()).to.equal(opens);
                worksheet.parent.config[name] = undefined;
                jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
            }
        }
    });

    it('keeps the saved value in a row that onchange deletes', () => {
        const type: Jspreadsheet.CustomEditor = {
            createCell(cell, value) {
                cell.textContent = value as string;
                return cell;
            },
            openEditor: (cell) => void cell.replaceChildren(document.createElement('input')),
            closeEditor(cell) {
                cell.textContent = 'E';
                return 'E';
            },
        };
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a'], ['b']], columns: [{ type }] }],
            onchange: (instance) => void instance.deleteRow(1, 1),
        })[0];
        const cell = worksheet.getCellFromCoords(0, 1);
        worksheet.openEditor(cell);
        worksheet.closeEditor(cell, true);
        worksheet.undo();
        expect(worksheet.getValue('A2')).to.equal('E');
        expect(worksheet.getCellFromCoords(0, 1).textContent).to.equal('E');
    });
});

describe('The content that a handler writes in a text cell', () => {
    it('stays after an error of oneditionend', () => {
        for (const save of [true, false]) {
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: [['a'], ['b']] }],
                onchange(instance, cell) {
                    cell!.textContent = 'mark';
                },
                oneditionend() {
                    throw new Error('handler');
                },
            })[0];
            const cell = worksheet.getCellFromCoords(0, 1);
            cell.textContent = 'app';
            worksheet.openEditor(cell);
            (cell.children[0] as HTMLInputElement).value = 'E';
            expect(() => worksheet.closeEditor(cell, save)).to.throw('handler');
            expect(cell.textContent).to.equal(save ? 'mark' : 'app');
        }
    });
});

describe('Numbers and texts of calls', () => {
    it('leave out the fraction of a number of rows or columns', () => {
        const events: number[][] = [];
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a', 'b', 'c', 'd']] }],
            onbeforedeletecolumn: (_, columns) => void events.push(columns),
        })[0];
        worksheet.deleteColumn(0, 2.5);
        expect(events).to.eql([[0, 1]]);
        expect(worksheet.getData()).to.eql([['c', 'd']]);
        worksheet.insertColumn(1.5, 0, true);
        worksheet.insertRow(1.5, 0);
        expect(worksheet.getData()).to.eql([
            ['', 'c', 'd'],
            ['', '', ''],
        ]);
    });

    it('empty the search box with an empty search', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a'], ['b']], search: true }] })[0];
        worksheet.search('a');
        worksheet.search('');
        expect(worksheet.searchInput.value).to.equal('');
        expect(worksheet.view.results).to.equal(null);
    });

    it('empty the search box also when a handler sets a filter', () => {
        let filters = false;
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a'], ['b'], ['c']], search: true, filters: true, pagination: 1 }],
            onchange(instance) {
                if (filters) {
                    filters = false;
                    instance.view.filters[0] = ['a'];
                    (instance as Worksheet).view.closeFilter(0);
                }
            },
        })[0];
        worksheet.search('c');
        worksheet.openEditor(worksheet.getCellFromCoords(0, 2));
        (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
        filters = true;
        worksheet.search('');
        expect(filters).to.equal(false);
        expect(worksheet.view.results).to.eql([0]);
        expect(worksheet.searchInput.value).to.equal('');
    });
});
