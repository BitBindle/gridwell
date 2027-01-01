import { expect } from 'chai';

import formula from '@jspreadsheet/formula';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

describe('Calculations', () => {
    it('Testing formula chain', () => {
        const test = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['1', ''],
                        ['', ''],
                        ['', ''],
                        ['', ''],
                        ['', ''],
                    ],
                },
            ],
        });

        test[0].setValue('B5', '=B3+A1');
        test[0].setValue('B3', '=A1+1');
        test[0].setValue('A1', '2');

        expect(test[0].getValue('B5', true)).to.equal('5');
    });

    it('keeps the backslashes and line breaks of a referenced text cell', () => {
        const texts = ['temp\\', 'line one\nline two', 'a\\tb'];
        const test = jspreadsheet(root, {
            worksheets: [
                {
                    data: texts.map((text, i) => [text, `=A${i + 1}`]),
                },
            ],
        });

        expect(test[0].getValue('B1', true)).to.equal(texts[0]);
        expect(test[0].getValue('B2', true)).to.equal(texts[1]);
        expect(test[0].getValue('B3', true)).to.equal(texts[2]);
    });

    it('keeps the quotes and backslashes of a referenced text cell', () => {
        const text = 'Say "hi" \\ bye';
        const test = jspreadsheet(root, {
            worksheets: [
                {
                    data: [[text, '=A1', '=B1']],
                },
            ],
        });

        expect(test[0].getValue('B1', true)).to.equal(text);
        expect(test[0].getValue('C1', true)).to.equal(text);
    });

    it('Keeps special characters inside string literals', () => {
        const test = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['="Total: $"&"100"', '="Smith & Co"', '="A1 <> $B$2 ^ 2!"', '="Say ""hi"" & bye"'],
                        ['10', '="Value: $"&A2', '=B1&" "&A2', '="a=b"&"!"'],
                    ],
                },
            ],
        });

        expect(test[0].getValue('A1', true)).to.equal('Total: $100');
        expect(test[0].getValue('B1', true)).to.equal('Smith &amp; Co');
        expect(test[0].getValue('C1', true)).to.equal('A1 &lt;&gt; $B$2 ^ 2!');
        expect(test[0].getValue('D1', true)).to.equal('Say "hi" &amp; bye');
        expect(test[0].getValue('B2', true)).to.equal('Value: $10');
        expect(test[0].getValue('C2', true)).to.equal('Smith &amp; Co 10');
        expect(test[0].getValue('D2', true)).to.equal('a=b!');
    });

    it('keeps the backslashes of a string literal (issue #21)', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['="a\\tb"', '="path\\data"', '="temp\\"', '="say ""a\\"" now"']] }] })[0];

        expect(['A1', 'B1', 'C1', 'D1'].map((name) => worksheet.getValue(name, true))).to.deep.equal(['a\\tb', 'path\\data', 'temp\\', 'say "a\\" now']);
    });

    it('does not read a cell name in a string literal as a reference (issue #17)', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['="A1"', '="B2"', '="A1 is "&A2'],
                        ['1', '="B2"&A2', ''],
                    ],
                },
            ],
        })[0];

        expect(['A1', 'B1', 'C1', 'B2'].map((name) => worksheet.getValue(name, true))).to.deep.equal(['A1', 'B2', 'A1 is 1', 'B21']);
        // Only the references outside the string literals are in the formula chain
        expect(worksheet.formulas.chain).to.deep.equal({ A2: ['C1', 'B2'] });
    });

    it('keeps a text with a colon after letters (issue #15)', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['C:\\temp', '=A1'],
                        ['x', '="C:\\temp"'],
                        ['Ratio A:B', '=A3'],
                        ['x', '="Ratio A:B"&" "&A5'],
                        ['Pages A:C', '="a\\:"'],
                    ],
                },
            ],
        })[0];

        expect(['B1', 'B2', 'B3', 'B4', 'B5'].map((name) => worksheet.getValue(name, true))).to.deep.equal([
            'C:\\temp',
            'C:\\temp',
            'Ratio A:B',
            'Ratio A:B Pages A:C',
            'a\\:',
        ]);
    });

    describe('Test updating formulas when adding new rows', () => {
        it('1', () => {
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            ['1', '2', '3', '=SUM(A2:C2)'],
                            ['4', '5', '6', '=SUM(A2:C2)'],
                            ['7', '8', '9', '=SUM(A2:C2)'],
                        ],
                        worksheetName: 'sheet1',
                    },
                ],
            });

            test[0].insertRow(1, 1, true);

            expect(test[0].getValue('D1')).to.equal('=SUM(A3:C3)');
            expect(test[0].getValue('D2')).to.equal('');
            expect(test[0].getValue('D3')).to.equal('=SUM(A3:C3)');
            expect(test[0].getValue('D4')).to.equal('=SUM(A3:C3)');
        });

        it('2', () => {
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            ['1', '2', '3', '=SUM(A2:C3)'],
                            ['4', '5', '6', '=SUM(A2:C3)'],
                            ['7', '8', '9', '=SUM(A2:C3)'],
                            ['10', '11', '12', '=SUM(A2:C3)'],
                        ],
                        worksheetName: 'sheet1',
                    },
                ],
            });

            test[0].insertRow(1, 1, true);

            expect(test[0].getValue('D1')).to.equal('=SUM(A3:C4)');
            expect(test[0].getValue('D2')).to.equal('');
            expect(test[0].getValue('D3')).to.equal('=SUM(A3:C4)');
            expect(test[0].getValue('D4')).to.equal('=SUM(A3:C4)');
            expect(test[0].getValue('D5')).to.equal('=SUM(A3:C4)');
        });

        it('3', () => {
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            ['1', '2', '3', '=SUM(A2:C3)'],
                            ['4', '5', '6', '=SUM(A2:C3)'],
                            ['7', '8', '9', '=SUM(A2:C3)'],
                            ['10', '11', '12', '=SUM(A2:C3)'],
                        ],
                        worksheetName: 'sheet1',
                    },
                ],
            });

            test[0].insertRow(1, 1, false);

            expect(test[0].getValue('D1')).to.equal('=SUM(A2:C4)');
            expect(test[0].getValue('D2')).to.equal('=SUM(A2:C4)');
            expect(test[0].getValue('D3')).to.equal('');
            expect(test[0].getValue('D4')).to.equal('=SUM(A2:C4)');
            expect(test[0].getValue('D5')).to.equal('=SUM(A2:C4)');
        });

        it('4', () => {
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            ['1', '2', '3', '=SUM(A2:C3)'],
                            ['4', '5', '6', '=SUM(A2:C3)'],
                            ['7', '8', '9', '=SUM(A2:C3)'],
                            ['10', '11', '12', '=SUM(A2:C3)'],
                        ],
                        worksheetName: 'sheet1',
                    },
                ],
            });

            test[0].insertRow(1, 2, true);

            expect(test[0].getValue('D1')).to.equal('=SUM(A2:C4)');
            expect(test[0].getValue('D2')).to.equal('=SUM(A2:C4)');
            expect(test[0].getValue('D3')).to.equal('');
            expect(test[0].getValue('D4')).to.equal('=SUM(A2:C4)');
            expect(test[0].getValue('D5')).to.equal('=SUM(A2:C4)');
        });

        it('5', () => {
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            ['1', '2', '3', '=SUM(A2:C3)'],
                            ['4', '5', '6', '=SUM(A2:C3)'],
                            ['7', '8', '9', '=SUM(A2:C3)'],
                            ['10', '11', '12', '=SUM(A2:C3)'],
                        ],
                        worksheetName: 'sheet1',
                    },
                ],
            });

            test[0].insertRow(1, 2, false);

            expect(test[0].getValue('D1')).to.equal('=SUM(A2:C3)');
            expect(test[0].getValue('D2')).to.equal('=SUM(A2:C3)');
            expect(test[0].getValue('D3')).to.equal('=SUM(A2:C3)');
            expect(test[0].getValue('D4')).to.equal('');
            expect(test[0].getValue('D5')).to.equal('=SUM(A2:C3)');
        });
    });

    describe('Test updating formulas when adding new columns', () => {
        it('1', () => {
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            ['1', '2', '3'],
                            ['4', '5', '6'],
                            ['7', '8', '9'],
                            ['=SUM(B1:B3)', '=SUM(B1:B3)', '=SUM(B1:B3)'],
                        ],
                        worksheetName: 'sheet1',
                    },
                ],
            });

            test[0].insertColumn(1, 1, true);

            expect(test[0].getValue('A4')).to.equal('=SUM(C1:C3)');
            expect(test[0].getValue('B4')).to.equal('');
            expect(test[0].getValue('C4')).to.equal('=SUM(C1:C3)');
            expect(test[0].getValue('D4')).to.equal('=SUM(C1:C3)');
        });

        it('2', () => {
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            ['1', '2', '3', '4'],
                            ['5', '6', '7', '8'],
                            ['9', '10', '11', '12'],
                            ['=SUM(B1:C3)', '=SUM(B1:C3)', '=SUM(B1:C3)', '=SUM(B1:C3)'],
                        ],
                        worksheetName: 'sheet1',
                    },
                ],
            });

            test[0].insertColumn(1, 1, true);

            expect(test[0].getValue('A4')).to.equal('=SUM(C1:D3)');
            expect(test[0].getValue('B4')).to.equal('');
            expect(test[0].getValue('C4')).to.equal('=SUM(C1:D3)');
            expect(test[0].getValue('D4')).to.equal('=SUM(C1:D3)');
            expect(test[0].getValue('E4')).to.equal('=SUM(C1:D3)');
        });

        it('3', () => {
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            ['1', '2', '3', '4'],
                            ['5', '6', '7', '8'],
                            ['9', '10', '11', '12'],
                            ['=SUM(B1:C3)', '=SUM(B1:C3)', '=SUM(B1:C3)', '=SUM(B1:C3)'],
                        ],
                        worksheetName: 'sheet1',
                    },
                ],
            });

            test[0].insertColumn(1, 1, false);

            expect(test[0].getValue('A4')).to.equal('=SUM(B1:D3)');
            expect(test[0].getValue('B4')).to.equal('=SUM(B1:D3)');
            expect(test[0].getValue('C4')).to.equal('');
            expect(test[0].getValue('D4')).to.equal('=SUM(B1:D3)');
            expect(test[0].getValue('E4')).to.equal('=SUM(B1:D3)');
        });

        it('4', () => {
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            ['1', '2', '3', '4'],
                            ['5', '6', '7', '8'],
                            ['9', '10', '11', '12'],
                            ['=SUM(B1:C3)', '=SUM(B1:C3)', '=SUM(B1:C3)', '=SUM(B1:C3)'],
                        ],
                        worksheetName: 'sheet1',
                    },
                ],
            });

            test[0].insertColumn(1, 2, true);

            expect(test[0].getValue('A4')).to.equal('=SUM(B1:D3)');
            expect(test[0].getValue('B4')).to.equal('=SUM(B1:D3)');
            expect(test[0].getValue('C4')).to.equal('');
            expect(test[0].getValue('D4')).to.equal('=SUM(B1:D3)');
            expect(test[0].getValue('E4')).to.equal('=SUM(B1:D3)');
        });

        it('5', () => {
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            ['1', '2', '3', '4'],
                            ['5', '6', '7', '8'],
                            ['9', '10', '11', '12'],
                            ['=SUM(B1:C3)', '=SUM(B1:C3)', '=SUM(B1:C3)', '=SUM(B1:C3)'],
                        ],
                        worksheetName: 'sheet1',
                    },
                ],
            });

            test[0].insertColumn(1, 2, false);

            expect(test[0].getValue('A4')).to.equal('=SUM(B1:C3)');
            expect(test[0].getValue('B4')).to.equal('=SUM(B1:C3)');
            expect(test[0].getValue('C4')).to.equal('=SUM(B1:C3)');
            expect(test[0].getValue('D4')).to.equal('');
            expect(test[0].getValue('E4')).to.equal('=SUM(B1:C3)');
        });

        it('6', () => {
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [[1, 2, 3], [1, 2, 3], [1, 2, 3], [1, 2, 3], [1, 2, 3], ['=SUM(A1:A4)']],
                        minDimensions: [5, 5],
                    },
                ],
            });

            test[0].deleteRow(1);

            expect(test[0].getValue('A5')).to.equal('=SUM(A1:A3)');
        });
    });

    describe('formulaEngine', () => {
        it('calculates a formula with the engine of the application', () => {
            const calls: [Jspreadsheet.WorksheetInstance, string, number | undefined, number | undefined][] = [];
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['1', '2', '=A1+B1']],
                    },
                ],
                formulaEngine: (worksheet, expression, x, y) => {
                    calls.push([worksheet, expression, x, y]);
                    return `engine ${expression}`;
                },
            });

            expect(test[0].getValue('C1', true)).to.equal('engine =A1+B1');
            expect(calls.length).to.equal(1);
            expect(calls[0][0]).to.equal(test[0]);
            expect(calls[0].slice(1)).to.eql(['=A1+B1', 2, 0]);
        });

        it('gives the engine the formula text as typed', () => {
            const expressions: string[] = [];
            jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['1', '2', '=SUM($A$1:B1)&"$A1:B2"']],
                    },
                ],
                formulaEngine: (worksheet, expression) => {
                    expressions.push(expression);
                    return '';
                },
            });

            expect(expressions).to.eql(['=SUM($A$1:B1)&"$A1:B2"']);
        });

        it('gives the engine the text that onbeforeformula returns', () => {
            const expressions: string[] = [];
            jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['1', '=A1']],
                    },
                ],
                onbeforeformula: () => '=A1*2',
                formulaEngine: (worksheet, expression) => {
                    expressions.push(expression);
                    return '';
                },
            });

            expect(expressions).to.eql(['=A1*2']);
        });

        it('calculates the dependent cells again when a referenced cell changes', () => {
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['1', '=DOUBLE(A1)']],
                    },
                ],
                formulaEngine: (worksheet) => Number(worksheet.getValueFromCoords(0, 0)) * 2,
            });

            expect(test[0].getValue('B1', true)).to.equal('2');

            test[0].setValue('A1', '5');

            expect(test[0].getValue('B1', true)).to.equal('10');
        });

        it('does not calculate the referenced cells before it calls the engine', () => {
            const expressions: string[] = [];
            jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['=1', '=A1']],
                    },
                ],
                formulaEngine: (worksheet, expression) => {
                    expressions.push(expression);
                    return '';
                },
            });

            expect(expressions).to.eql(['=1', '=A1']);
        });

        it('gives the engine the coordinates as numbers when a cell element is set', () => {
            const calls: [string, number | undefined, number | undefined][] = [];
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['1', '2', '']],
                    },
                ],
                formulaEngine: (worksheet, expression, x, y) => {
                    calls.push([expression, x, y]);
                    return '';
                },
            });

            test[0].setValue(test[0].getCell('C1'), '=A1*B1');

            expect(calls).to.eql([['=A1*B1', 2, 0]]);
        });

        it('gives the engine no coordinates when executeFormula gets none', () => {
            const calls: [string, number | undefined, number | undefined][] = [];
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['1', '2']],
                    },
                ],
                formulaEngine: (worksheet, expression, x, y) => {
                    calls.push([expression, x, y]);
                    return '';
                },
            });

            test[0].executeFormula('=A1+B1');

            expect(calls).to.eql([['=A1+B1', undefined, undefined]]);
        });

        it('shows #ERROR when the engine throws', () => {
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['=A2']],
                    },
                ],
                formulaEngine: () => {
                    throw new Error('Unknown function');
                },
            });

            expect(test[0].getValue('A1', true)).to.equal('#ERROR');
        });

        it('calculates with the formula plugin when the option is not set', () => {
            const test = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['1', '2', '=A1+B1']],
                    },
                ],
            });

            expect(test[0].getValue('C1', true)).to.equal('3');
        });
    });

    it('reads a formatted number with the decimal separator of its column, also in column 0', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [['1,5', '1,5', '=A1*2', '=B1*2']],
                    columns: [{ decimal: ',' }, { decimal: ',' }, {}, {}],
                },
            ],
        })[0];

        expect(worksheet.getValueFromCoords(2, 0, true)).to.equal('3');
        expect(worksheet.getValueFromCoords(3, 0, true)).to.equal('3');
    });
});

describe('A referenced text in a formula (issue #129)', () => {
    const calculate = (text: string, column: Jspreadsheet.Column = {}) => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [[text, '=A1']], columns: [column, {}] }] })[0];
        return worksheet.getValue('B1', true);
    };

    it('stays a text when it has letters or digits in other places', () => {
        expect(calculate('Room 12b')).to.equal('Room 12b');
        expect(calculate('A1-B2')).to.equal('A1-B2');
        expect(calculate('01/02/2024')).to.equal('01/02/2024');
        expect(calculate('2024-01-05')).to.equal('2024-01-05');
        expect(calculate('1.2.3')).to.equal('1.2.3');
    });

    it('is a number when it is a formatted number', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['$ 1,234.50', '=A1*2'],
                        ['-$5', '=A2*2'],
                        ['50%', '=A3*2'],
                        ['$ 0', '=A4+1'],
                    ],
                },
            ],
        })[0];

        expect(worksheet.getValue('B1', true)).to.equal('2469');
        expect(worksheet.getValue('B2', true)).to.equal('-10');
        expect(worksheet.getValue('B3', true)).to.equal('100');
        expect(worksheet.getValue('B4', true)).to.equal('1');
        expect(calculate('1 234,5 €', { decimal: ',' })).to.equal('1234.5');
    });
});

describe('The formula chain of a worksheet', () => {
    const create = (data: Jspreadsheet.CellValue[][]) => jspreadsheet(root, { worksheets: [{ data }] })[0];

    it('is empty before a formula is calculated', () => {
        const worksheet = create([['1', '2']]);

        expect(worksheet.formulas.chain).to.eql({});
    });

    it('keeps the cells whose formulas refer to a cell, once each', () => {
        const worksheet = create([['1', '2', '=A1+B1', '=A1']]);

        worksheet.setValue('D1', '=A1*2');

        expect(worksheet.formulas.chain).to.eql({ A1: ['C1', 'D1'], B1: ['C1'] });
    });

    it('renames the cells after a row is added above them', () => {
        const worksheet = create([
            ['1', '=A1'],
            ['2', '=A2'],
        ]);

        worksheet.insertRow(1, 0, true);

        expect(worksheet.formulas.chain).to.eql({ A2: ['B2'], A3: ['B3'] });
        expect(worksheet.getValue('B2')).to.equal('=A2');
    });

    it('add and rename change the chain', () => {
        const worksheet = create([['1']]);

        worksheet.formulas.add('A1', 'B1');
        worksheet.formulas.add('A1', 'B1');
        worksheet.formulas.add('A1', 'C1');
        worksheet.formulas.rename({ A1: 'A2', C1: 'C2' });

        expect(worksheet.formulas.chain).to.eql({ A2: ['B1', 'C2'] });
    });

    it('calculates the cells in the chain again when a cell changes', () => {
        const worksheet = create([['1', '=A1+1']]);

        worksheet.setValue('A1', '5');

        expect(worksheet.getValue('B1', true)).to.equal('6');
        expect(worksheet.formulas.chain.A1).to.eql(['B1']);
    });

    it('is not shared between worksheets', async () => {
        const worksheets = jspreadsheet(root, { worksheets: [{ data: [['1', '=A1']] }, { data: [['2']] }] });
        await new Promise((resolve) => setTimeout(resolve));

        expect(worksheets[0].formulas).to.not.equal(worksheets[1].formulas);
        expect(worksheets[1].formulas.chain).to.eql({});
    });
});

describe('The formula chain', () => {
    it('keeps no formula of executeFormula without coordinates in the chain, so that setValue still works', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['1', '=A1']] }] })[0];

        expect(worksheet.executeFormula('=A1+1')).to.equal(2);
        expect(worksheet.formulas.chain).to.eql({ A1: ['B1'] });

        worksheet.setValue('A1', '7');

        expect(worksheet.getValue('B1', true)).to.equal('7');
    });

    it('removes a cell that is no longer a formula from the chain of the cell it referred to (issue #43)', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['1', '=A1*2', '=A1*3']] }] })[0];

        expect(worksheet.formulas.chain.A1).to.deep.equal(['B1', 'C1']);

        worksheet.setValue('B1', '5');
        worksheet.setValue('A1', '2');

        expect(worksheet.formulas.chain.A1).to.deep.equal(['C1']);
        expect(worksheet.getData()).to.deep.equal([['2', '5', '=A1*3']]);
        expect(worksheet.getValue('C1', true)).to.equal('6');
    });
});

describe('Without a formula engine', () => {
    const warn = console.warn;
    let warnings: unknown[][] = [];

    beforeEach(() => {
        jspreadsheet.setFormulaEngine(null);
        warnings = [];
        console.warn = (...args: unknown[]) => warnings.push(args);
    });

    afterEach(() => {
        console.warn = warn;
        jspreadsheet.setFormulaEngine(formula);
    });

    // The first test, because the console says it once
    it('shows #ENGINE for the formulas, and says once in the console why', () => {
        const test = jspreadsheet(root, {
            worksheets: [{ data: [['1', '=A1+1', '=B1*2']] }],
        });
        jspreadsheet(root, {
            worksheets: [{ data: [['=1+1']] }],
        });

        expect(test[0].getValue('A1', true)).to.equal('1');
        expect(test[0].getValue('B1', true)).to.equal('#ENGINE');
        expect(test[0].getValue('C1', true)).to.equal('#ENGINE');
        // The data keeps the formulas
        expect(test[0].getData()).to.eql([['1', '=A1+1', '=B1*2']]);
        expect(warnings.length).to.equal(1);
        expect(String(warnings[0][0])).to.contain('jspreadsheet.setFormulaEngine');
    });

    it('gives #ENGINE from executeFormula', () => {
        const test = jspreadsheet(root, {
            worksheets: [{ data: [['1']] }],
        });

        expect(test[0].executeFormula('=A1+1')).to.equal('#ENGINE');
    });

    it('calculates with the formulaEngine option of the spreadsheet', () => {
        const test = jspreadsheet(root, {
            worksheets: [{ data: [['1', '=A1+1']] }],
            formulaEngine: () => 'calculated',
        });

        expect(test[0].getValue('B1', true)).to.equal('calculated');
    });

    it('calculates a formula with an engine that is registered later, when the formula is calculated again', () => {
        const test = jspreadsheet(root, {
            worksheets: [{ data: [['1', '=A1+1']] }],
        });

        expect(test[0].getValue('B1', true)).to.equal('#ENGINE');

        jspreadsheet.setFormulaEngine(formula);
        test[0].setValue('A1', '5');

        expect(test[0].getValue('B1', true)).to.equal('6');
    });

    it('gives the engine the formula, the values of its references and the worksheet', () => {
        const calls: [string, Record<string, unknown>, number | undefined, number | undefined, Jspreadsheet.WorksheetInstance][] = [];
        jspreadsheet.setFormulaEngine((expression, variables, x, y, instance) => {
            calls.push([expression, variables, x, y, instance]);
            return 3;
        });

        const test = jspreadsheet(root, {
            worksheets: [{ data: [['1', 'a', '=A1&B1']] }],
        });

        expect(test[0].getValue('C1', true)).to.equal('3');
        expect(calls.length).to.equal(1);
        expect(calls[0].slice(0, 4)).to.eql(['A1&B1', { A1: 1, B1: '"a"' }, 2, 0]);
        expect(calls[0][4]).to.equal(test[0]);
    });

    it('throws for an engine that is not a function', () => {
        // @ts-expect-error -- an application without the typings can pass the module object
        expect(() => jspreadsheet.setFormulaEngine({ formula })).to.throw(TypeError);
    });
});

describe('Formulas after changes of other cells', () => {
    const text = (worksheet: Worksheet, name: string) => worksheet.getCell(name).textContent;

    it('shows the new results after a merge empties a cell, and after its undo and redo', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['1', '2', '=B1+1', '=C1+1']] }] })[0];
        worksheet.setMerge('A1', 2, 1);
        expect([text(worksheet, 'C1'), text(worksheet, 'D1')]).to.eql(['1', '2']);
        worksheet.undo();
        expect([text(worksheet, 'C1'), text(worksheet, 'D1')]).to.eql(['3', '4']);
        worksheet.redo();
        expect([text(worksheet, 'C1'), text(worksheet, 'D1')]).to.eql(['1', '2']);
    });

    it('calculates each formula once after many merges, without an event for it', () => {
        const count = 20;
        let calculated = 0;
        const changed: unknown[] = [];
        const data = Array.from({ length: count }, (_, y) => [y % 2 ? '' : '1', `x${y}`, `=SUM(A1:A${count})+SUM(B1:B${count})`]);
        const ranges = Object.fromEntries(Array.from({ length: count / 2 }, (_, k) => [`A${2 * k + 1}`, [1, 2] as [number, number]]));
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data, mergeCells: { ...ranges } }],
            formulaEngine: () => {
                calculated++;
                return 1;
            },
            onchange: (_element, _cell, x) => changed.push(Number(x)),
        })[0];
        // Once for each cell in the build. The covered cells were empty.
        expect(calculated).to.equal(count);

        calculated = 0;
        worksheet.replaceMerges({ B1: [1, 4], B5: [1, 4] });
        expect([calculated, changed.includes(2)]).to.eql([count, false]);
    });

    it('undoes a merge over a circular reference, and keeps the undo and the events on', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['1', '=C1+1', '=B1+1', '=B1+1', '=C1+1']] }] })[0];
        worksheet.setMerge('A1', 2, 1);
        worksheet.undo();
        expect([worksheet.getMerge(), worksheet.getValue('B1'), worksheet.history.ignore, worksheet.parent.ignoreEvents]).to.eql([{}, '=C1+1', false, false]);
    });

    it('ends the calculation of a circular reference that other formulas name', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['1', '5', '=B1+1', '=B1+1', '=C1+1']] }] })[0];
        const texts = () => ['A1', 'B1', 'C1', 'D1', 'E1'].map((name) => text(worksheet, name));
        for (const change of [() => worksheet.undo(), () => worksheet.setValue('B1', '5')]) {
            worksheet.setValue('B1', '=C1+1');
            expect(texts()).to.eql(['1', '#ERROR', '#ERROR', '#ERROR', '#ERROR']);
            change();
            expect(texts()).to.eql(['1', '5', '6', '6', '7']);
            worksheet.setValue('B1', '7');
            expect(texts()).to.eql(['1', '7', '8', '8', '9']);
            worksheet.setValue('B1', '5');
        }
    });

    /** An engine with SUM, which the formula plugin does not find in jsdom. */
    const useSum = () =>
        jspreadsheet.setFormulaEngine((expression, variables, x, y, worksheet) =>
            expression.startsWith('SUM(')
                ? Object.values(variables).reduce((sum: number, value) => sum + (Number(value) || 0), 0)
                : formula(expression, variables, x, y, worksheet)
        );
    afterEach(() => jspreadsheet.setFormulaEngine(formula));

    it('ends the calculation of two columns whose formulas name the whole other column', () => {
        useSum();
        const n = 10;
        const data = Array.from({ length: n }, () => ['1', `=SUM(C1:C${n},A1)`, `=SUM(B1:B${n})`]);
        const worksheet = jspreadsheet(root, { worksheets: [{ data }] })[0];
        worksheet.setValue('A1', '2');
        expect(['B1', 'C10'].map((name) => text(worksheet, name))).to.eql(['#ERROR', '#ERROR']);
        worksheet.setValue(
            data.map((_, y) => ({ x: 1, y })),
            '1'
        );
        expect(text(worksheet, 'C10')).to.equal('10');
    });

    it('calculates a formula that depends on a cell in several ways once, after the formulas that it names', () => {
        const changes: string[] = [];
        // Each row names the two rows before it, so the number of ways grows with each row
        const data = Array.from({ length: 40 }, (_, y) => [y < 2 ? '1' : `=A${y}+A${y - 1}`]);
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data }],
            onchange: (instance, _cell, _x, y) => changes.push(`${y}:${text(instance as Worksheet, `A${Number(y) + 1}`)}`),
        })[0];
        worksheet.setValue('A1', '2');
        expect(changes.length).to.equal(39);
        expect(changes.slice(0, 4)).to.eql(['0:2', '2:3', '3:4', '4:7']);
        expect(text(worksheet, 'A40')).to.equal('141422324');
    });

    it('shows the results when an onchange handler of a formula changes the cell that it names', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['1', '=A1*2', '=B1+1']] }],
            onchange: (instance, _cell, x) => {
                if (Number(x) === 1) {
                    (instance as Worksheet).setValue('A1', '3');
                }
            },
        })[0];
        worksheet.setValue('A1', '9');
        expect(['A1', 'B1', 'C1'].map((name) => text(worksheet, name))).to.eql(['3', '6', '7']);
    });

    it('shows the last result of a merged range whose first cell is left of the column window', () => {
        const columns = Array.from({ length: 400 }, () => ({ width: 50 }));
        const formulas: Record<string, string> = { '0,0': '1', '1,0': '=A1+1', '5,1': '=A1+5' };
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    columns,
                    freezeColumns: 2,
                    freezeRows: 1,
                    rowSource: { count: 20, row: (y) => columns.map((_, x) => formulas[`${x},${y}`] ?? ''), columnWindow: true },
                    mergeCells: { F2: [300, 1] },
                    tableOverflow: true,
                    tableWidth: '500px',
                },
            ],
            onchange: (instance, _cell, x) => {
                if (Number(x) === 1 && (instance as Worksheet).getValue('A1') !== '3') {
                    (instance as Worksheet).setValue('A1', '3');
                }
            },
        })[0];
        Object.defineProperty(worksheet.content, 'clientWidth', { value: 500 });
        worksheet.content.scrollLeft = 6000;
        worksheet.content.dispatchEvent(new Event('scroll'));
        expect(worksheet.records[1][5]).to.equal(undefined);
        worksheet.setValue('A1', '50');
        expect([...worksheet.tbody.querySelectorAll('td[colspan]')].map((cell) => cell.textContent).filter(Boolean)).to.eql(['8']);
    });

    it('calculates all formulas when an onchange handler inserts a row and a column before them', () => {
        let inserted = false;
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['1', '=A1+1'],
                        ['', '=B1+1'],
                        ['x', '=A1+5'],
                    ],
                },
            ],
            onchange: (instance, _cell, x) => {
                if (Number(x) === 1 && !inserted) {
                    inserted = true;
                    (instance as Worksheet).insertRow(1, 0, true);
                    (instance as Worksheet).insertColumn(1, 0, true);
                }
            },
        })[0];
        worksheet.setValue('A1', '3');
        expect(['B2', 'C2', 'C3', 'C4'].map((name) => text(worksheet, name))).to.eql(['3', '4', '5', '8']);
    });

    it('calculates a formula with a range again after a sort, its undo and its redo', () => {
        useSum();
        const data = ['5', '1', '3', '2', '4', '6', '7'].map((a) => [a, '']);
        data[5][1] = '=SUM(A1:A3)';
        data[6][1] = '=B6*10';
        const worksheet = jspreadsheet(root, { worksheets: [{ data }] })[0];
        const results = () => ['B6', 'B7'].map((name) => text(worksheet, name));
        expect(results()).to.eql(['9', '90']);
        worksheet.orderBy(0, 0);
        // The ends of the range follow their cells
        expect(worksheet.getValue('B6')).to.equal('=SUM(A5:A3)');
        expect(results()).to.eql(['12', '120']);
        worksheet.undo();
        expect(results()).to.eql(['9', '90']);
        worksheet.redo();
        expect(results()).to.eql(['12', '120']);
        worksheet.setValue('A4', '14');
        expect(results()).to.eql(['22', '220']);
    });

    it('calculates a formula with a range again after a move and an insert that change its cells', () => {
        useSum();
        const data = ['5', '4', '3', '2', '1', '', ''].map((a) => [a, '']);
        data[5][1] = '=SUM(A1:A2)';
        data[6][1] = '=B6*10';
        const worksheet = jspreadsheet(root, { worksheets: [{ data, footers: [['=SUM(A1:A2)']] }] })[0];
        const results = () => [text(worksheet, 'B6'), text(worksheet, 'B7'), worksheet.tfoot!.textContent];
        expect(results()).to.eql(['9', '90', '9']);
        worksheet.moveRow(1, 4);
        expect(worksheet.getValue('B6')).to.equal('=SUM(A1:A5)');
        expect(results()).to.eql(['15', '150', '8']);
        worksheet.undo();
        expect(results()).to.eql(['9', '90', '9']);

        // A cell of the new row is in the range
        worksheet.insertRow(1, 1, true);
        worksheet.setValue('A2', '100');
        expect([text(worksheet, 'B7'), text(worksheet, 'B8'), worksheet.tfoot!.textContent]).to.eql(['109', '1090', '109']);
    });

    it('gives a covered 0 back in the undo of a merge', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['1', 0]] }] })[0];
        worksheet.setMerge('A1', 2, 1);
        worksheet.undo();
        expect(worksheet.getData()).to.eql([['1', 0]]);
    });

    it('shows the result of a footer again in the undo of a delete that gave a cell of it #REF!', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['=A3+1'], ['2'], ['3']], footers: [['=A1+A2']] }] })[0];
        worksheet.deleteRow(2, 1);
        worksheet.undo();
        expect(worksheet.tfoot!.textContent).to.equal('6');
    });

    it('gives the value of a covered read-only cell back in the undo of a merge', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['1', '2', '=B1']], columns: [{}, { readOnly: true }] }] })[0];
        worksheet.setMerge('A1', 2, 1);
        expect(worksheet.getData()).to.eql([['1', '', '=B1']]);
        worksheet.undo();
        expect(worksheet.getData()).to.eql([['1', '2', '=B1']]);
        expect(text(worksheet, 'C1')).to.equal('2');
    });

    it('merges a cell whose former formula cell is deleted', () => {
        const worksheet = jspreadsheet(root, {
            confirm: () => true,
            worksheets: [
                {
                    data: [
                        ['1', '2', ''],
                        ['', '', ''],
                        ['', '', '=B1'],
                    ],
                },
            ],
        })[0];
        worksheet.setValue('C3', '5');
        worksheet.deleteRow(2, 1);
        worksheet.setMerge('A1', 2, 1);
        expect(worksheet.getMerge()).to.eql({ A1: [2, 1] });
    });

    it('keeps the references to a covered cell when its range moves', () => {
        const data = [
            ['1', '', ''],
            ['2', '', '=B3+1'],
            ['3', '', ''],
            ['4', '', ''],
        ];
        const worksheet = jspreadsheet(root, { confirm: () => true, worksheets: [{ data }] })[0];
        worksheet.setMerge('A3', 2, 1);
        worksheet.insertRow(1, 0, true);
        expect(worksheet.getValue('C3')).to.equal('=B4+1');
        worksheet.undo();
        expect(worksheet.getValue('C2')).to.equal('=B3+1');
        worksheet.moveRow(3, 0);
        expect(worksheet.getValue('C3')).to.equal('=B4+1');
    });

    it('sets a value after setData with fewer rows than the formulas had', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['1'], ['2'], ['=A1+1']] }] })[0];
        worksheet.setData([['5'], ['6']]);
        worksheet.setValue('A1', '7');
        expect(worksheet.getData()).to.eql([['7'], ['6']]);
    });

    it('shows no error for a formula that names a cell whose formula named it before', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['=B1+1', '=C1+1', '5']] }] })[0];
        worksheet.setValue('A1', '3');
        worksheet.setValue('C1', '=A1+1');
        expect(['A1', 'B1', 'C1'].map((name) => text(worksheet, name))).to.eql(['3', '5', '4']);
    });

    describe('of many cells', () => {
        const cells = (...changes: [number, number, Jspreadsheet.CellValue][]) => changes.map(([x, y, value]) => ({ x, y, value }));

        // Count the calculations of a cell. An undo and a redo dispatch no event, so its render counts them.
        function load(data: Jspreadsheet.CellValue[][], counted = 1) {
            const counts = { calculated: 0 };
            const changes: string[] = [];
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data,
                        columns: data[0].map((_, x) => ({
                            render: () => {
                                counts.calculated += x === counted ? 1 : 0;
                            },
                        })),
                    },
                ],
                onchange: (instance, cell, x, y, value) => {
                    changes.push(`${getCellName(Number(x), Number(y))} ${value}`);
                },
            })[0];
            counts.calculated = 0;
            const calculated = () => {
                const { calculated: count } = counts;
                counts.calculated = 0;
                return count;
            };
            return { worksheet, changes, calculated };
        }
        const getCellName = (x: number, y: number) => `${String.fromCharCode(65 + x)}${y + 1}`;

        it('calculates a formula once for setValue, its undo and its redo', () => {
            const { worksheet, changes, calculated } = load([
                ['1', '=A1+A2+A3'],
                ['2', ''],
                ['3', ''],
            ]);

            worksheet.setValue(cells([0, 0, '10'], [0, 1, '20'], [0, 2, '30']));
            expect([text(worksheet, 'B1'), calculated()]).to.eql(['60', 1]);
            expect(changes).to.eql(['A1 10', 'A2 20', 'A3 30', 'B1 =A1+A2+A3']);

            worksheet.undo();
            expect([text(worksheet, 'B1'), calculated()]).to.eql(['6', 1]);
            worksheet.redo();
            expect([text(worksheet, 'B1'), calculated()]).to.eql(['60', 1]);
        });

        it('calculates a formula once for a paste and for a fill', () => {
            const { worksheet, calculated } = load([
                ['1', '=A1+A2+A3'],
                ['2', ''],
                ['3', ''],
            ]);
            worksheet.updateSelectionFromCoords(0, 0, 0, 0);
            worksheet.paste(0, 0, '10\n20\n30');
            expect([text(worksheet, 'B1'), calculated()]).to.eql(['60', 1]);

            // The fill stops at a cell with a value
            worksheet.setValue(['A2', 'A3'], '');
            calculated();
            worksheet.updateSelectionFromCoords(0, 0, 0, 0);
            worksheet.pointer.fill(worksheet.getCell('A2'), worksheet.getCell('A3'));
            expect(worksheet.getColumnData(0)).to.eql(['10', 11, 12]);
            expect([text(worksheet, 'B1'), calculated()]).to.eql(['33', 1]);
        });

        it('calculates each formula of a chain once in the undo', () => {
            const { worksheet, calculated } = load([['1', '=A1+1'], ...Array.from({ length: 9 }, (_, y) => ['', `=B${y + 1}+1`])]);
            worksheet.setValue('A1', '5');
            calculated();
            worksheet.undo();
            expect([text(worksheet, 'B10'), calculated()]).to.eql(['11', 10]);
        });

        it('calculates a changed formula again only when a cell that it names changes after it', () => {
            const { worksheet, changes } = load([['1', '', '3', '']]);

            worksheet.setValue(cells([0, 0, '5'], [1, 0, '=A1+1'], [3, 0, '=C1+1'], [2, 0, '7']));

            expect(['B1', 'D1'].map((name) => text(worksheet, name))).to.eql(['6', '8']);
            expect(changes).to.eql(['A1 5', 'B1 =A1+1', 'D1 =C1+1', 'C1 7', 'D1 =C1+1']);

            worksheet.undo();
            expect(worksheet.getData()).to.eql([['1', '', '3', '']]);
            worksheet.redo();
            expect(['B1', 'D1'].map((name) => text(worksheet, name))).to.eql(['6', '8']);
        });

        it('shows an error in all cells of a circle that setValue makes, and the results after its undo', () => {
            const { worksheet } = load([['1', '2', '=A1+B1']]);
            worksheet.setValue(cells([0, 0, '=B1'], [1, 0, '=A1']));
            expect(['A1', 'B1', 'C1'].map((name) => text(worksheet, name))).to.eql(['#ERROR', '#ERROR', '#ERROR']);
            worksheet.undo();
            expect(['A1', 'B1', 'C1'].map((name) => text(worksheet, name))).to.eql(['1', '2', '3']);
        });

        it('shows the results when a handler of a formula changes the cells again', () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: [['1', '2', '=A1+B1']] }],
                onchange: (instance, cell, x) => {
                    if (Number(x) === 2) {
                        instance.setValue(cells([0, 0, '100'], [1, 0, '200']));
                    }
                },
            })[0];
            worksheet.setValue(cells([0, 0, '10'], [1, 0, '20']));
            expect(worksheet.getData()).to.eql([['100', '200', '=A1+B1']]);
            expect(text(worksheet, 'C1')).to.equal('300');
        });

        for (const [name, change] of [
            ['setValue', (worksheet: Worksheet) => worksheet.setValue(cells([0, 0, '10'], [0, 1, '20'], [0, 2, 'bad']))],
            ['a paste', (worksheet: Worksheet) => worksheet.paste(0, 0, '10\n20\nbad')],
        ] as const) {
            it(`calculates the formulas of the cells that ${name} changed before a handler throws`, () => {
                const worksheet = jspreadsheet(root, {
                    worksheets: [{ data: [['1', '=A1+A2'], ['2'], ['3']] }],
                    onchange: (instance, cell, x, y, value) => {
                        if (value === 'bad') {
                            throw new Error('handler');
                        }
                    },
                })[0];
                expect(() => change(worksheet)).to.throw('handler');
                expect(text(worksheet, 'B1')).to.equal('30');
            });
        }

        it('shows the result for the value that onbeforechange gives a formula', () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: [['1', '=A1+1', '']] }],
                onbeforechange: (instance, cell, x) => (Number(x) === 1 ? '99' : undefined),
            })[0];
            worksheet.setValue(cells([0, 0, '5'], [2, 0, '=B1+1']));
            expect(text(worksheet, 'C1')).to.equal('100');
        });

        for (const refresh of ['refreshRows', 'resetRows'] as const) {
            it(`calculates the formulas when a handler calls ${refresh} in the row source mode`, () => {
                const store: Jspreadsheet.CellValue[][] = [
                    ['1', '2', '=A2+B2'],
                    ['3', '4', ''],
                ];
                const worksheet = jspreadsheet(root, {
                    worksheets: [{ columns: [{}, {}, {}], tableOverflow: true, rowSource: { count: 2, row: (y) => [...store[y]] } }],
                    onchange: (instance, cell, x, y, value) => {
                        store[Number(y)][Number(x)] = value!;
                        if (refresh === 'refreshRows') {
                            instance.refreshRows(Number(y), Number(y));
                        } else {
                            instance.resetRows();
                        }
                    },
                })[0];
                worksheet.setValue('A2', '10');
                expect(text(worksheet, 'C1')).to.equal('14');
                worksheet.setValueFromCoords(1, 1, '20');
                expect(text(worksheet, 'C1')).to.equal('30');
                worksheet.setValue(cells([0, 1, '1'], [1, 1, '2']));
                expect(text(worksheet, 'C1')).to.equal('3');
            });
        }

        it('calculates the formulas when a handler inserts a row during the change', () => {
            let inserted = false;
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: [['1', '=A1+1']] }],
                onchange: (instance) => {
                    if (!inserted) {
                        inserted = true;
                        instance.insertRow(1, 0, true);
                    }
                },
            })[0];
            worksheet.setValue([{ x: 0, y: 0, value: '5' }]);
            expect(worksheet.getData()).to.eql([
                ['', ''],
                ['5', '=A2+1'],
            ]);
            expect(text(worksheet, 'B2')).to.equal('6');
        });
    });
});

describe('A formula that names a cell outside the table', () => {
    const texts = (worksheet: Worksheet) => worksheet.records.map((row) => row.map((cell) => cell.element.textContent));

    it('calculates when a new row or column gives the cell a value, and after the undo and the redo', () => {
        const [rows] = jspreadsheet(root, { worksheets: [{ data: [[1, '=A2*2', '=B1+1']] }] });
        rows.insertRow([7], 0, false);
        expect(texts(rows)[0]).to.eql(['1', '14', '15']);
        rows.undo();
        expect(texts(rows)).to.eql([['1', '0', '1']]);
        rows.redo();
        expect(texts(rows)[0]).to.eql(['1', '14', '15']);
        root.innerHTML = '';
        const [columns] = jspreadsheet(root, { worksheets: [{ data: [['=C1*2', 1]] }] });
        columns.insertColumn([5], 1, false);
        expect(texts(columns)).to.eql([['10', '1', '5']]);
        columns.undo();
        expect(texts(columns)).to.eql([['0', '1']]);
    });
});

describe('A formula with a range around an inserted row or column', () => {
    it('shows the result of the old range after the undo', () => {
        const calls: unknown[] = [];
        const [rows] = jspreadsheet(root, {
            worksheets: [{ data: [[1, '=A1+A2+A3'], [2], [3]], footers: [['=A1+A3']] }],
            onbeforeformula: (instance, text, x) => void (x != null && calls.push(text)),
        });
        const first = () => rows.getCell('B1')!.textContent;
        rows.setValue('B1', '=SUMMARY(A1:A3)');
        rows.parent.config.formulaEngine = (instance, text) => {
            const [, from, to] = /A(\d+):A(\d+)/.exec(text) ?? [];
            return (instance.getColumnData(0) as number[]).slice(Number(from) - 1, Number(to)).reduce((sum, value) => sum + Number(value), 0);
        };
        rows.insertRow([10], 0, false);
        expect(first()).to.equal('16');
        calls.length = 0;
        rows.undo();
        expect(rows.getValue('B1')).to.equal('=SUMMARY(A1:A3)');
        expect(first()).to.equal('6');
        rows.redo();
        expect(first()).to.equal('16');
        rows.undo();

        // A range that goes past the last row calculates once
        rows.setValue('B1', '=SUMMARY(A1:A9)');
        calls.length = 0;
        rows.insertRow([5]);
        expect(first()).to.equal('11');
        expect(calls.length).to.equal(1);
    });
});

describe('A formula in a column with the type hidden', () => {
    it('shows its result, and calculates after a change', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [[1, '=A1+1', 3]], columns: [{}, { type: 'hidden' }, {}] }] });
        expect(worksheet.getValue('B1', true)).to.equal('2');
        worksheet.setValue('A1', 5);
        worksheet.showColumn(1);
        expect(worksheet.getCell('B1').textContent).to.equal('6');
        expect(worksheet.getValue('B1')).to.equal('=A1+1');
    });
});

describe('Cell names in lower case (issue #344)', () => {
    it('calculates a formula of the data, and gives its names in upper case', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['2', '=a1+1', '=b1*2', '=$a$1+A$1+$a1']] }] });
        expect(worksheet.getRowData(0, true)).to.eql(['2', '3', '6', '6']);
        expect(worksheet.getRowData(0)).to.eql(['2', '=A1+1', '=B1*2', '=$A$1+A$1+$A1']);
        worksheet.setValue('A1', '5');
        expect(worksheet.getRowData(0, true)).to.eql(['5', '6', '12', '15']);
    });

    it('calculates a formula that the user types, and keeps it through an undo and a redo', () => {
        const changes: unknown[] = [];
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: [['2', '']] }],
            onbeforechange: (instance, cell, x, y, value) => void changes.push(value),
            onchange: (instance, cell, x, y, value) => void changes.push(value),
        });
        const cell = worksheet.getCell('B1')!;
        worksheet.openEditor(cell);
        (cell.children[0] as HTMLInputElement).value = '=a1+1';
        worksheet.closeEditor(cell, true);
        expect(cell.textContent).to.equal('3');
        expect(changes).to.eql(['=A1+1', '=A1+1']);
        worksheet.undo();
        expect(cell.textContent).to.equal('');
        worksheet.redo();
        expect(cell.textContent).to.equal('3');
        expect(worksheet.getValue('B1')).to.equal('=A1+1');
    });

    it('calculates the formulas of a paste, of new rows and columns, of setData and of an onbeforechange handler', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: [['2', '']] }],
            onbeforechange: (instance, cell, x, y, value) => (value === 'handler' ? '=a1+4' : undefined),
        });
        worksheet.paste(1, 0, '=a1+1');
        expect(worksheet.getCell('B1')!.textContent).to.equal('3');
        worksheet.setValue('B1', 'handler');
        expect(worksheet.getCell('B1')!.textContent).to.equal('6');
        worksheet.insertRow(['1', '=a1+2']);
        expect(worksheet.getCell('B2')!.textContent).to.equal('4');
        worksheet.insertColumn(['=a1+3', '=a2+3']);
        expect(worksheet.getColumnData(2, true)).to.eql(['5', '4']);
        worksheet.setData([['7', '=a1+1']]);
        expect(worksheet.getCell('B1')!.textContent).to.equal('8');
    });

    it('moves the names with an inserted row', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['2', '=a1+1']], footers: [['=a1*2', '']] }] });
        worksheet.insertRow(1, 0, true);
        expect(worksheet.getValue('B2')).to.equal('=A2+1');
        expect(worksheet.getCell('B2')!.textContent).to.equal('3');
        expect(worksheet.tfoot!.textContent).to.equal('4');
    });

    it('calculates a footer and executeFormula', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['2', '3']], footers: [['=a1+b1', '']] }] });
        expect(worksheet.tfoot!.textContent).to.equal('5');
        expect(worksheet.executeFormula('=a1*b1')).to.equal(6);
    });

    it('calculates the formulas in the row source mode, with and without a column window', () => {
        for (const columnWindow of [false, true]) {
            const [worksheet] = jspreadsheet(root, {
                worksheets: [{ rowSource: { count: 100, columnWindow, row: (y) => [`${y}`, `=a${y + 1}+1`] }, columns: [{}, {}], tableOverflow: true }],
            });
            expect(worksheet.getCell('B1')!.textContent).to.equal('1');
            expect(worksheet.getCell('B3')!.textContent).to.equal('3');
            root.innerHTML = '';
        }
    });

    it('keeps the texts in quotes, the functions, the other worksheets and the names that are longer', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['']] }], formulaEngine: () => 'x' });
        for (const [text, expected = text] of [
            ['="a1"&a1&"say ""b2"" a1"', '="a1"&A1&"say ""b2"" a1"'],
            ["='a1'&a1", "='a1'&A1"],
            ['=log10(a1)+log2 (b2)', '=log10(A1)+log2 (B2)'],
            ['=sheet1!a1:b2+a1', '=sheet1!a1:b2+A1'],
            ["='my a1'!$a$1+a1", "='my a1'!$a$1+A1"],
            ['=Übersicht1!a1+größe1'],
            ['=rate1*1e5+_a1+x.a1+a1.b+a1b+a0'],
            ['="a1'],
            ['a1'],
            [' =a1'],
            ['=-a1%+(b2)', '=-A1%+(B2)'],
            ['=aB1+Zz10:$aa$2', '=AB1+ZZ10:$AA$2'],
            ['=a01', '=A01'],
            // A letter with a separate accent
            ['=te\u0301a1'],
        ] as [string, string?][]) {
            worksheet.setValue('A1', text);
            expect(worksheet.getValue('A1')).to.equal(expected);
        }
    });

    it('reads a very long name in a short time', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['']] }], formulaEngine: () => 'x' });
        const text = `=${'x'.repeat(200000)}`;
        worksheet.setValue('A1', text);
        expect(worksheet.getValue('A1')).to.equal(text);
    });

    it('does not count the same formula in lower case as a change', () => {
        let changes = 0;
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['2', '=A1+1']] }], onchange: () => void changes++ });
        const cell = worksheet.getCell('B1')!;
        worksheet.openEditor(cell);
        (cell.children[0] as HTMLInputElement).value = '=a1+1';
        worksheet.closeEditor(cell, true);
        expect(changes).to.equal(0);
        expect(cell.textContent).to.equal('3');
    });

    it('shows a footer that the application froze', () => {
        const footers = Object.freeze([Object.freeze(['a', '=A1'])]) as unknown as string[][];
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['2', '']], footers }] });
        expect(worksheet.tfoot!.textContent).to.equal('a2');
    });

    it('calculates the formula of a merged range that starts far above the window', async () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [
                {
                    rowSource: { count: 5000, row: (y) => [y === 0 ? '=5+b2001' : '', `${y}`] },
                    columns: [{}, {}],
                    mergeCells: { A1: [1, 3000] },
                    tableOverflow: true,
                },
            ],
        });
        await new Promise((resolve) => setTimeout(resolve));
        worksheet.scrollToRow(2000);
        const texts = worksheet.records.filter(Boolean).map((row) => row[0].element.textContent);
        expect([...new Set(texts.filter(Boolean))]).to.eql(['2005']);
    });

    it('keeps the text when the formulas are off', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['=a1']], footers: [['=a1']] }], parseFormulas: false });
        expect(worksheet.getCell('A1')!.textContent).to.equal('=a1');
        worksheet.setValue('A1', '=b1');
        expect(worksheet.getValue('A1')).to.equal('=b1');
        expect(worksheet.tfoot!.textContent).to.equal('=a1');
    });
});
