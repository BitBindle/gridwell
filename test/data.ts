import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet } from './support/jspreadsheet';

describe('Use the data method', () => {
    it('getData and it returns the data properly', () => {
        const instance = jspreadsheet(root, {
            tabs: true,
            worksheets: [
                {
                    minDimensions: [7, 7],
                    data: [
                        [1, 2, 3],
                        [3, 2, 1],
                        [4, 5, 6],
                        [6, 5, 4],
                        [9, 12, 15],
                    ],
                    worksheetName: 'Countries',
                },
            ],
        });

        const data = instance[0].getData();

        expect(data.length).to.eq(7);
        expect(data[0].length).to.eq(7);

        expect(data[0][0]).to.eq(1);
        expect(data[0][1]).to.eq(2);
        expect(data[0][2]).to.eq(3);
        expect(data[1][0]).to.eq(3);
        expect(data[1][1]).to.eq(2);
        expect(data[1][2]).to.eq(1);
        expect(data[2][0]).to.eq(4);
        expect(data[2][1]).to.eq(5);
        expect(data[2][2]).to.eq(6);
        expect(data[3][0]).to.eq(6);
        expect(data[3][1]).to.eq(5);
        expect(data[3][2]).to.eq(4);
        expect(data[4][0]).to.eq(9);
        expect(data[4][1]).to.eq(12);
        expect(data[4][2]).to.eq(15);
    });

    it('setData and it sets data properly', () => {
        const instance = jspreadsheet(root, {
            tabs: true,
            worksheets: [
                {
                    minDimensions: [7, 7],
                    worksheetName: 'Countries',
                },
            ],
        });

        instance[0].setData([
            ['Hello', 'World'],
            ['Testing', 'CE'],
        ]);

        const table = root.querySelector('tbody')!;
        const rows = table.children;
        const firstRow = rows[0];
        const secondRow = rows[1];

        expect(firstRow.children[1].innerHTML).to.include('Hello');
        expect(firstRow.children[1].innerHTML).not.to.include('World');
        expect(firstRow.children[2].innerHTML).to.include('World');
        expect(firstRow.children[2].innerHTML).not.to.include('Hello');

        expect(secondRow.children[1].innerHTML).to.include('Testing');
        expect(secondRow.children[1].innerHTML).not.to.include('CE');
        expect(secondRow.children[2].innerHTML).to.include('CE');
        expect(secondRow.children[2].innerHTML).not.to.include('Testing');
    });

    it('setValue and it sets the value of a cell', () => {
        const instance = jspreadsheet(root, {
            tabs: true,
            worksheets: [
                {
                    minDimensions: [7, 7],
                    data: [
                        ['Hello', 'World'],
                        ['Testing', 'CE'],
                    ],
                    worksheetName: 'Countries',
                },
            ],
        });

        const table = root.querySelector('tbody')!;
        const rows = table.children;
        const firstRow = rows[0];
        const secondRow = rows[1];

        expect(firstRow.children[1].innerHTML).to.include('Hello');
        expect(firstRow.children[2].innerHTML).to.include('World');
        expect(secondRow.children[1].innerHTML).to.include('Testing');
        expect(secondRow.children[2].innerHTML).to.include('CE');

        instance[0].setValue('A1', 'New Value');

        expect(firstRow.children[1].innerHTML).to.include('New Value');
        expect(firstRow.children[2].innerHTML).to.include('World');

        instance[0].setValue('A1', 'olleH');
        instance[0].setValue('B1', 'dlroW');

        expect(firstRow.children[1].innerHTML).to.include('olleH');
        expect(firstRow.children[2].innerHTML).to.include('dlroW');

        instance[0].setValue('B2', 'TESTING');

        expect(secondRow.children[1].innerHTML).to.include('Testing');
        expect(secondRow.children[2].innerHTML).to.include('TESTING');
    });

    it('setValue with a list gives the value argument to each item without its own value', () => {
        const instance = jspreadsheet(root, {
            worksheets: [
                {
                    minDimensions: [3, 1],
                },
            ],
        });

        instance[0].setValue([{ x: 0, y: 0, value: 'first' }, { x: 1, y: 0 }, 'C1'], 'default');

        expect(instance[0].getValue('A1')).to.equal('first');
        expect(instance[0].getValue('B1')).to.equal('default');
        expect(instance[0].getValue('C1')).to.equal('default');
    });

    it('getValue and it gets the value from the cell', () => {
        const instance = jspreadsheet(root, {
            tabs: true,
            worksheets: [
                {
                    minDimensions: [7, 7],
                    data: [
                        ['Hello', 'World'],
                        ['Testing', 'CE'],
                    ],
                    worksheetName: 'Countries',
                },
            ],
        });

        expect(instance[0].getValue('A1')).to.include('Hello');
        expect(instance[0].getValue('B1')).to.include('World');
        expect(instance[0].getValue('A2')).to.include('Testing');
        expect(instance[0].getValue('B2')).to.include('CE');
    });

    it('getValueFromCoords and it gets the not processed cell value', () => {
        const instance = jspreadsheet(root, {
            tabs: true,
            worksheets: [
                {
                    minDimensions: [7, 7],
                    data: [
                        ['=1+1', '=2+2'],
                        ['Testing', 'CE'],
                    ],
                    worksheetName: 'Countries',
                },
            ],
        });

        expect(instance[0].getValueFromCoords(0, 0)).to.include('=1+1');
        expect(instance[0].getValueFromCoords(1, 0)).to.include('=2+2');
        expect(instance[0].getValueFromCoords(0, 1)).to.include('Testing');
        expect(instance[0].getValueFromCoords(1, 1)).to.include('CE');
    });

    it('getValueFromCoords and it gets the processed cell value', () => {
        const instance = jspreadsheet(root, {
            tabs: true,
            worksheets: [
                {
                    minDimensions: [7, 7],
                    data: [
                        ['=1+1', '=2+2'],
                        ['Testing', 'CE'],
                    ],
                    worksheetName: 'Countries',
                },
            ],
        });

        expect(instance[0].getValueFromCoords(0, 0, true)).to.include('2');
        expect(instance[0].getValueFromCoords(1, 0, true)).to.include('4');
        expect(instance[0].getValueFromCoords(0, 1, true)).to.include('Testing');
        expect(instance[0].getValueFromCoords(1, 1, true)).to.include('CE');
    });

    it('setValueFromCoords and it sets the value of a cell', () => {
        const instance = jspreadsheet(root, {
            tabs: true,
            worksheets: [
                {
                    minDimensions: [7, 7],
                    data: [
                        ['Hello', 'World'],
                        ['Testing', 'CE'],
                    ],
                    worksheetName: 'Countries',
                },
            ],
        });

        const table = root.querySelector('tbody')!;
        const rows = table.children;
        const firstRow = rows[0];
        const secondRow = rows[1];

        expect(firstRow.children[1].innerHTML).to.include('Hello');
        expect(firstRow.children[2].innerHTML).to.include('World');
        expect(secondRow.children[1].innerHTML).to.include('Testing');
        expect(secondRow.children[2].innerHTML).to.include('CE');

        instance[0].setValueFromCoords(0, 0, 'New Value');

        expect(firstRow.children[1].innerHTML).to.include('New Value');
        expect(firstRow.children[2].innerHTML).to.include('World');

        instance[0].setValueFromCoords(0, 0, 'olleH');
        instance[0].setValueFromCoords(1, 0, 'dlroW');

        expect(firstRow.children[1].innerHTML).to.include('olleH');
        expect(firstRow.children[2].innerHTML).to.include('dlroW');

        instance[0].setValueFromCoords(1, 1, 'TESTING');

        expect(secondRow.children[1].innerHTML).to.include('Testing');
        expect(secondRow.children[2].innerHTML).to.include('TESTING');
    });

    it('setValueFromCoords history', () => {
        const instance = jspreadsheet(root, {
            tabs: true,
            worksheets: [
                {
                    minDimensions: [7, 7],
                    data: [
                        ['Hello', 'World'],
                        ['Testing', 'CE'],
                    ],
                    worksheetName: 'Countries',
                },
            ],
        });

        const table = root.querySelector('tbody')!;
        const rows = table.children;
        const firstRow = rows[0];

        instance[0].setValueFromCoords(0, 0, 'New Value');

        expect(firstRow.children[1].innerHTML).to.include('New Value');

        instance[0].undo();

        expect(firstRow.children[1].innerHTML).to.include('Hello');

        instance[0].redo();

        expect(firstRow.children[1].innerHTML).to.include('New Value');
    });
});

describe('Get the data as text, as objects or from a range', () => {
    const create = () =>
        jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        [1, 2, '=A1+B1'],
                        [4, 5, '=A2+B2'],
                    ],
                },
            ],
        })[0];

    it('getData with a delimiter returns the rows as text', () => {
        const worksheet = create();

        expect(worksheet.getData(false, false, ';')).to.equal('1;2;=A1+B1\r\n4;5;=A2+B2\r\n');
        expect(worksheet.getData(false, true, ',')).to.equal('1,2,3\r\n4,5,9\r\n');
    });

    it('getData with asJson returns each row as an object', () => {
        const worksheet = create();

        expect(worksheet.getData(false, false, null, true)).to.eql([
            { 0: 1, 1: 2, 2: '=A1+B1' },
            { 0: 4, 1: 5, 2: '=A2+B2' },
        ]);
    });

    it('getData with highlighted returns only the selected cells', () => {
        const worksheet = create();

        worksheet.updateSelectionFromCoords(1, 0, 2, 1);

        expect(worksheet.getData(true)).to.eql([
            [2, '=A1+B1'],
            [5, '=A2+B2'],
        ]);
        expect(worksheet.getData(true, true)).to.eql([
            ['2', '3'],
            ['5', '9'],
        ]);
    });

    it('getDataFromRange returns the values of a range', () => {
        const worksheet = create();

        expect(worksheet.getDataFromRange('B1:C2')).to.eql([
            [2, '=A1+B1'],
            [5, '=A2+B2'],
        ]);
        expect(worksheet.getDataFromRange('B1:C2', true)).to.eql([
            ['2', '3'],
            ['5', '9'],
        ]);
    });

    it('setData changes rows of objects to arrays by the column names', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    columns: [{ name: 'city' }, { name: 'country' }],
                },
            ],
        })[0];

        worksheet.setData([
            { country: 'France', city: 'Paris' },
            { city: 'Rome', country: 'Italy' },
        ]);

        expect(worksheet.getData()).to.eql([
            ['Paris', 'France'],
            ['Rome', 'Italy'],
        ]);
        expect(worksheet.getValue('A2')).to.equal('Rome');
    });
});

describe('Get the value of a cell that is missing or holds the text undefined', () => {
    it('getValue and getValueFromCoords return the text undefined of a cell (issue #36)', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['undefined', 'x']] }] })[0];

        expect(worksheet.getValue('A1')).to.equal('undefined');
        expect(worksheet.getValueFromCoords(0, 0)).to.equal('undefined');
        expect(worksheet.getValue('B1')).to.equal('x');
    });

    it('getValue and getValueFromCoords return null for a column outside the data (issue #49)', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a', 'b'], ['c']], columns: [{}, {}] }] })[0];

        expect(worksheet.getValue('C1')).to.equal(null);
        expect(worksheet.getValueFromCoords(2, 0)).to.equal(null);
        expect(worksheet.getValue('A5')).to.equal(null);
        expect(worksheet.getValueFromCoords(0, 4)).to.equal(null);
    });
});

describe('setData with more columns than the worksheet has', () => {
    it('adds the missing columns when setData gets more columns than the worksheet has', () => {
        const events: string[] = [];
        const worksheet = jspreadsheet(root, {
            onevent: (name) => {
                events.push(name);
            },
            worksheets: [{ data: [['a', 'b']], footers: [['x', 'y']], nestedHeaders: [[{ title: 'n', colspan: 2 }]], filters: true, freezeColumns: 1 }],
        })[0];
        events.length = 0;
        const data = [
            ['a', 'b', 'c', 'd'],
            ['1', '2', '3', '4'],
        ];
        worksheet.setData(data.map((row) => [...row]));
        expect(worksheet.getData()).to.eql(data);
        expect(events).not.to.include('oninsertcolumn');
        const rows = [worksheet.headerContainer, worksheet.filter!, worksheet.tfoot!.children[0], ...worksheet.tbody.children];
        expect(rows.map((row) => row.children.length)).to.eql([5, 5, 5, 5, 5]);
        expect(worksheet.thead.children[0].children[1].getAttribute('colspan')).to.equal('4');
        worksheet.setValueFromCoords(3, 1, 'z');
        expect(worksheet.getCell('D2').textContent).to.equal('z');
    });

    it('adds the missing columns when the application added their options before setData', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a', 'b']], columns: [{}, {}] }] })[0];
        worksheet.options.columns.push({ title: 'New', width: 70 });
        worksheet.setData([['1', '2', '3', '4']]);
        expect(worksheet.getData()).to.eql([['1', '2', '3', '4']]);
        expect([worksheet.getHeader(2), worksheet.getWidth(2), worksheet.options.columns.length]).to.eql(['New', 70, 4]);
    });

    it('keeps the data and the selection when setData adds columns while a cell is selected', () => {
        const data = (columns: string, rows: number) => Array.from({ length: rows }, (_, y) => [...columns].map((name) => `${name}${y + 1}`));
        for (const options of [{}, { pagination: 2 }, { lazyLoading: true, tableOverflow: true }, { freezeColumns: 1 }, { mergeCells: { A1: [2, 2] } }]) {
            // The last selected row is not in the shorter data
            for (const rows of [4, 2]) {
                const worksheet = jspreadsheet(root, { worksheets: [{ data: data('ab', 4), ...options } as Jspreadsheet.WorksheetOptions] })[0];
                worksheet.updateSelectionFromCoords(1, 0, 1, 3);
                worksheet.setData(data('abc', rows));
                expect(worksheet.getData()).to.have.length(rows);
                expect(worksheet.getData()[rows - 1][2]).to.equal(`c${rows}`);
                expect(worksheet.headers).to.have.length(3);
                expect(worksheet.tbody.children.length).to.be.greaterThan(0);
                jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
            }
        }

        // The application adds a column to its own arrays
        const own = data('ab', 3);
        const worksheet = jspreadsheet(root, { worksheets: [{ data: own }] })[0];
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        for (const [y, row] of own.entries()) {
            row.push(`c${y + 1}`);
        }
        worksheet.setData(own);
        expect(worksheet.getData()).to.eql(data('abc', 3));
    });
});

describe('A change of a cell that the worksheet does not have', () => {
    it('does not change the cells of another row or column in a large worksheet', () => {
        const getRows = () => Array.from({ length: 130 }, (_, y) => ['a', 'b', 'c'].map((name) => `${name}${y}`));
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: getRows() }] });
        const values = getRows().map((row, y) => `x${y}`);
        for (const index of [-1, -5, NaN, 130]) {
            worksheet.setColumnData(index, values);
            worksheet.setRowData(index, values);
        }
        expect(worksheet.getData()).to.eql(getRows());
    });

    it('changes only the other cells', () => {
        const changes: unknown[] = [];
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: [['a', 'b']] }],
            onchange: (instance, cell, x, y, value) => void changes.push([Number(x), Number(y), value]),
        });
        worksheet.setValue('Z9', 'x');
        worksheet.setValueFromCoords(0, 5, 'x');
        worksheet.setValueFromCoords(-1, 0, 'x');
        worksheet.setRowData(3, ['x', 'x']);
        worksheet.setColumnData(7, ['x']);
        worksheet.setValue(['A0', 'A-1', 'A1:B1', '1', '10', ''], 'x');
        expect(changes).to.eql([]);
        worksheet.setValue(['C1', 'B1', 'A2'], 'y');
        expect(changes).to.eql([[1, 0, 'y']]);
        expect(worksheet.getData()).to.eql([['a', 'y']]);
        worksheet.undo();
        expect(worksheet.getData()).to.eql([['a', 'b']]);
    });
});

describe('setData with fewer rows', () => {
    it('removes a selection that the new data does not have, so that the keys work', async () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['a'], ['b'], ['c']] }] });
        await new Promise((resolve) => setTimeout(resolve));
        const press = () => worksheet.element.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter', keyCode: 13, which: 13, bubbles: true }));
        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        worksheet.setData([['x'], ['y']]);
        expect(worksheet.getSelection()).to.eql([0, 1, 0, 1]);
        worksheet.setData([['x']]);
        expect(worksheet.getSelection()).to.equal(null);
        press();
        expect(worksheet.getData()).to.eql([['x']]);
        expect(worksheet.getCell('A1').tabIndex).to.equal(0);
    });

    it('keeps the selection and the page of the spare rows and columns', () => {
        const data = () => [['a'], ['b'], ['c'], ['d']];
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: data(), minSpareRows: 1, minSpareCols: 1, pagination: 2 }] });
        worksheet.page(2);
        for (const range of [
            [0, 4, 0, 4],
            [1, 0, 1, 4],
        ] as [number, number, number, number][]) {
            worksheet.updateSelectionFromCoords(...range);
            worksheet.setData(data());
            expect(worksheet.getSelection()).to.eql(range);
            expect(worksheet.tbody.textContent).to.equal('5');
        }
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.setData([]);
        expect(worksheet.getSelection()).to.eql([0, 0, 0, 0]);
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.parent.config.onbeforeinsertrow = () => false;
        worksheet.setData(data());
        worksheet.updateSelectionFromCoords(0, 3, 0, 3);
        worksheet.setData(data().slice(1));
        expect(worksheet.getSelection()).to.equal(null);
    });

    it('keeps the place of a selection in more than one spare row or column', () => {
        const data = () => [['a'], ['b']];
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: data(), minSpareRows: 3, minSpareCols: 2 }] });
        for (const range of [
            [0, 2, 0, 2],
            [1, 2, 1, 4],
            [0, 1, 1, 3],
        ] as [number, number, number, number][]) {
            worksheet.updateSelectionFromCoords(...range);
            worksheet.setData(data());
            expect(worksheet.getSelection()).to.eql(range);
        }
    });

    it('shows the last page when the worksheet cannot add the spare rows', () => {
        const data = (length: number) => Array.from({ length }, (_, y) => [`a${y}`]);
        for (const length of [2, 0]) {
            const [worksheet] = jspreadsheet(root, {
                worksheets: [{ data: data(8), pagination: 2, minSpareRows: 3, allowInsertRow: false }],
            });
            worksheet.page(3);
            worksheet.setData(data(length));
            expect(worksheet.view.pageNumber).to.equal(0);
            expect(worksheet.tbody.children.length).to.equal(length);
            root.innerHTML = '';
        }
    });

    it('shows the last page when the page does not exist any more', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: ['a', 'b', 'c', 'd', 'e'].map((value) => [value]), pagination: 2 }],
        });
        worksheet.page(2);
        worksheet.setData([['x'], ['y'], ['z']]);
        expect(worksheet.tbody.textContent).to.equal('3z');
        worksheet.setData([]);
        worksheet.setData([['x']]);
        expect(worksheet.tbody.textContent).to.equal('1x');
    });
});
