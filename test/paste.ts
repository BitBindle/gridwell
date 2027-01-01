import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

// jsdom has no execCommand, which a copy calls. The library does not read its result.
global.document.execCommand = function execCommandMock() {
    return true;
};

const fixtureData = () => [
    ['Mazda', 2001, 2000, 1],
    ['Peugeot', 2010, 5000, '=B2+C2'],
    ['Honda Fit', 2009, 3000, '=B3+C3'],
    ['Honda CRV', 2010, 6000, '=B4+C4'],
];

describe('Paste', () => {
    it('no expand', () => {
        const sheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: fixtureData(),
                },
            ],
        })[0];

        const pasteText = '0-0\t0-1\t0-2\t0-3\n1-0\t1-1\t1-2\t1-3\n2-0\t2-1\t2-2\t2-3\n3-0\t3-1\t3-2\t3-3';
        sheet.updateSelectionFromCoords(0, 0, 0, 0);
        sheet.paste(sheet.selection.range![0], sheet.selection.range![1], pasteText);

        expect(sheet.getData()).to.eql([
            ['0-0', '0-1', '0-2', '0-3'],
            ['1-0', '1-1', '1-2', '1-3'],
            ['2-0', '2-1', '2-2', '2-3'],
            ['3-0', '3-1', '3-2', '3-3'],
        ]);
    });

    it('expand', () => {
        const sheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: fixtureData(),
                },
            ],
        })[0];

        const pasteText = '0-0\t0-1\t0-2\t0-3\n1-0\t1-1\t1-2\t1-3\n2-0\t2-1\t2-2\t2-3\n3-0\t3-1\t3-2\t3-3';
        sheet.updateSelectionFromCoords(3, 3, 3, 3);
        sheet.paste(sheet.selection.range![0], sheet.selection.range![1], pasteText);

        expect(sheet.getData()).to.eql([
            ['Mazda', 2001, 2000, 1, '', '', ''],
            ['Peugeot', 2010, 5000, '=B2+C2', '', '', ''],
            ['Honda Fit', 2009, 3000, '=B3+C3', '', '', ''],
            ['Honda CRV', 2010, 6000, '0-0', '0-1', '0-2', '0-3'],
            ['', '', '', '1-0', '1-1', '1-2', '1-3'],
            ['', '', '', '2-0', '2-1', '2-2', '2-3'],
            ['', '', '', '3-0', '3-1', '3-2', '3-3'],
        ]);
    });

    it('repeat horizontal', () => {
        const sheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: fixtureData(),
                },
            ],
        })[0];

        const pasteText = '0-0\t0-1';
        sheet.updateSelectionFromCoords(0, 0, 4, 0);
        sheet.paste(sheet.selection.range![0], sheet.selection.range![1], pasteText);

        expect(sheet.getData()).to.eql([
            ['0-0', '0-1', '0-0', '0-1'],
            ['Peugeot', 2010, 5000, '=B2+C2'],
            ['Honda Fit', 2009, 3000, '=B3+C3'],
            ['Honda CRV', 2010, 6000, '=B4+C4'],
        ]);
    });

    it('repeat vertical', () => {
        const sheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: fixtureData(),
                },
            ],
        })[0];

        const pasteText = '0-0\n1-0';
        sheet.updateSelectionFromCoords(0, 0, 0, 4);
        sheet.paste(sheet.selection.range![0], sheet.selection.range![1], pasteText);

        expect(sheet.getData()).to.eql([
            ['0-0', 2001, 2000, 1],
            ['1-0', 2010, 5000, '=B2+C2'],
            ['0-0', 2009, 3000, '=B3+C3'],
            ['1-0', 2010, 6000, '=B4+C4'],
        ]);
    });

    it('repeat rectangle', () => {
        const sheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: fixtureData(),
                },
            ],
        })[0];

        const pasteText = '0-0\t0-1\n1-0\t1-1';
        sheet.updateSelectionFromCoords(1, 0, 1, 3);
        sheet.paste(sheet.selection.range![0], sheet.selection.range![1], pasteText);

        expect(sheet.getData()).to.eql([
            ['Mazda', '0-0', '0-1', 1],
            ['Peugeot', '1-0', '1-1', '=B2+C2'],
            ['Honda Fit', '0-0', '0-1', '=B3+C3'],
            ['Honda CRV', '1-0', '1-1', '=B4+C4'],
        ]);
    });

    it('skip hidden column', () => {
        const sheet = jspreadsheet(root, {
            worksheets: [
                {
                    columns: [
                        { type: 'text' },
                        { type: 'text' },
                        { type: 'hidden' }, // paste is skipped.
                        { type: 'text' },
                    ],
                    data: fixtureData(),
                },
            ],
        })[0];

        const pasteText = '0-0\t0-1\n1-0\t1-1';
        sheet.updateSelectionFromCoords(1, 0, 1, 0);
        sheet.paste(sheet.selection.range![0], sheet.selection.range![1], pasteText);

        expect(sheet.getData()).to.eql([
            ['Mazda', '0-0', 2000, '0-1'],
            ['Peugeot', '1-0', 5000, '1-1'],
            ['Honda Fit', 2009, 3000, '=B3+C3'],
            ['Honda CRV', 2010, 6000, '=B4+C4'],
        ]);
    });

    it('skip hidden row', () => {
        const sheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: fixtureData(),
                },
            ],
        })[0];

        const pasteText = '0-0\t0-1\n1-0\t1-1';
        sheet.hideRow(1);
        sheet.updateSelectionFromCoords(1, 0, 1, 0);
        sheet.paste(sheet.selection.range![0], sheet.selection.range![1], pasteText);

        expect(sheet.getData()).to.eql([
            ['Mazda', '0-0', '0-1', 1],
            ['Peugeot', 2010, 5000, '=B2+C2'],
            ['Honda Fit', '1-0', '1-1', '=B3+C3'],
            ['Honda CRV', 2010, 6000, '=B4+C4'],
        ]);
    });

    it('see https://github.com/jspreadsheet/ce/pull/1717#issuecomment-2576060698', () => {
        const sheet = jspreadsheet(root, {
            worksheets: [
                {
                    minDimensions: [4, 4],
                    data: [
                        [1, 2],
                        [3, 4],
                    ],
                },
            ],
        })[0];

        sheet.updateSelectionFromCoords(0, 0, 1, 1);
        sheet.copy();
        sheet.hideRow(0);
        sheet.hideColumn(0);
        sheet.updateSelectionFromCoords(2, 2, 2, 2);
        sheet.paste(sheet.selection.range![0], sheet.selection.range![1], sheet.clipboard.data);

        expect(sheet.getData()).to.eql([
            [1, 2, '', ''],
            [3, 4, '', ''],
            ['', '', '1', '2'],
            ['', '', '3', '4'],
        ]);
    });

    it('see https://github.com/jspreadsheet/ce/pull/1717#issuecomment-2580087207', () => {
        const sheet = jspreadsheet(root, {
            worksheets: [
                {
                    minDimensions: [10, 4],
                    data: [
                        [1, 2, 3],
                        [4, 5, 6],
                    ],
                },
            ],
        })[0];

        sheet.updateSelectionFromCoords(0, 0, 2, 1);
        sheet.copy();
        sheet.hideColumn(8);
        sheet.hideColumn(9);
        sheet.hideRow(3);
        sheet.updateSelectionFromCoords(7, 2, 7, 2);
        expect(sheet.getData()).to.eql([
            [1, 2, 3, '', '', '', '', '', '', ''],
            [4, 5, 6, '', '', '', '', '', '', ''],
            ['', '', '', '', '', '', '', '', '', ''],
            ['', '', '', '', '', '', '', '', '', ''],
        ]);

        sheet.paste(7, 2, sheet.clipboard.data);

        expect(sheet.getData()).to.eql([
            [1, 2, 3, '', '', '', '', '', '', '', '', ''],
            [4, 5, 6, '', '', '', '', '', '', '', '', ''],
            ['', '', '', '', '', '', '', '1', '', '', '2', '3'],
            ['', '', '', '', '', '', '', '', '', '', '', ''],
            ['', '', '', '', '', '', '', '4', '', '', '5', '6'],
        ]);
    });

    it('large data paste', () => {
        const count: Record<string, number> = {};
        const sheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: fixtureData(),
                },
            ],
            onevent: (event) => {
                count[event] = (count[event] ?? 0) + 1;
            },
        })[0];

        const pasteText = new Array(1000)
            .fill(0)
            .map((v, i) =>
                new Array(20)
                    .fill(0)
                    .map((v2, i2) => `${i}-${i2}`)
                    .join('\t')
            )
            .join('\n');
        sheet.updateSelectionFromCoords(3, 3, 3, 3);
        sheet.paste(sheet.selection.range![0], sheet.selection.range![1], pasteText);
        expect(count.onbeforechange).to.eql(20000);
        expect(count.onbeforeinsertcolumn).to.eql(1);
        expect(count.onbeforeinsertrow).to.eql(1);
        expect(count.onchange).to.eql(20000);
        expect(count.oninsertcolumn).to.eql(1);
        expect(count.oninsertrow).to.eql(1);
        expect(count.onselection).to.eql(3);
    }).timeout(10 * 1000);

    it('expand with hidden cells', () => {
        const count: Record<string, number> = {};
        const sheet = jspreadsheet(root, {
            worksheets: [
                {
                    columns: [
                        { type: 'text' },
                        { type: 'text' },
                        { type: 'hidden' }, // paste is skipped.
                        { type: 'text' },
                    ],
                    data: fixtureData(),
                },
            ],
            onevent: (event) => {
                count[event] = (count[event] ?? 0) + 1;
            },
        })[0];

        const pasteText = '0-0\t0-1\t0-2\t0-3\n1-0\t1-1\t1-2\t1-3\n2-0\t2-1\t2-2\t2-3\n3-0\t3-1\t3-2\t3-3';
        sheet.hideRow(2);
        sheet.updateSelectionFromCoords(1, 1, 1, 1);
        sheet.paste(sheet.selection.range![0], sheet.selection.range![1], pasteText);
        expect(sheet.getData()).to.eql([
            ['Mazda', 2001, 2000, 1, '', ''],
            ['Peugeot', '0-0', 5000, '0-1', '0-2', '0-3'],
            ['Honda Fit', 2009, 3000, '=B3+C3', '', ''],
            ['Honda CRV', '1-0', 6000, '1-1', '1-2', '1-3'],
            ['', '2-0', '', '2-1', '2-2', '2-3'],
            ['', '3-0', '', '3-1', '3-2', '3-3'],
        ]);
        expect(count.onbeforeinsertcolumn).to.eql(1);
        expect(count.onbeforeinsertrow).to.eql(1);
    }).timeout(10 * 1000);

    it('copy and paste with style', () => {
        const sheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: fixtureData(),
                },
            ],
        })[0];

        sheet.setStyle('A1', 'color', 'red');
        sheet.updateSelectionFromCoords(0, 0, 1, 1);
        sheet.copy();
        sheet.paste(2, 2, sheet.clipboard.data);
        expect(sheet.getData()).to.eql([
            ['Mazda', 2001, 2000, 1],
            ['Peugeot', 2010, 5000, '=B2+C2'],
            ['Honda Fit', 2009, 'Mazda', '2001'],
            ['Honda CRV', 2010, 'Peugeot', '2010'],
        ]);
        expect(sheet.getStyle('A1', 'color')).to.eql('red');
        expect(sheet.getStyle('C3', 'color')).to.eql('red');
    });

    it('copy and repeat paste with style', () => {
        global.document.execCommand = function execCommandMock() {
            return true;
        };

        const sheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: fixtureData(),
                },
            ],
        })[0];

        sheet.setStyle('A1', 'color', 'red');
        sheet.updateSelectionFromCoords(0, 0, 1, 0);
        sheet.copy();
        sheet.updateSelectionFromCoords(0, 2, 4, 4);
        sheet.paste(0, 2, sheet.clipboard.data);
        expect(sheet.getData()).to.eql([
            ['Mazda', 2001, 2000, 1],
            ['Peugeot', 2010, 5000, '=B2+C2'],
            ['Mazda', '2001', 'Mazda', '2001'],
            ['Mazda', '2001', 'Mazda', '2001'],
        ]);
        //
        expect(sheet.getStyle('A1', 'color')).to.eql('red');
        //
        expect(sheet.getStyle('A3', 'color')).to.eql('red');
        expect(sheet.getStyle('B3', 'color')).to.eql('');
        expect(sheet.getStyle('C3', 'color')).to.eql('red');
        expect(sheet.getStyle('D3', 'color')).to.eql('');
        //
        expect(sheet.getStyle('A4', 'color')).to.eql('red');
        expect(sheet.getStyle('B4', 'color')).to.eql('');
        expect(sheet.getStyle('C4', 'color')).to.eql('red');
        expect(sheet.getStyle('D4', 'color')).to.eql('');
    });

    it('copy and paste to another sheet', async () => {
        global.document.execCommand = function execCommandMock() {
            return true;
        };

        let isLoaded = false;
        const sheets = jspreadsheet(root, {
            tabs: true,
            worksheets: [
                {
                    data: fixtureData(),
                    worksheetName: 'Sheet1',
                },
                {
                    data: fixtureData(),
                    worksheetName: 'Sheet2',
                },
            ],
            onload: () => {
                isLoaded = true;
            },
        });

        const awaitLoop = (resolve: (value?: unknown) => void) => {
            setTimeout(() => {
                if (isLoaded) {
                    resolve();
                } else {
                    resolve(awaitLoop);
                }
            }, 100);
        };
        // NOTE: jpreadsheet constructor is acutally async. So it waits for load events in await.
        await new Promise(awaitLoop);

        const from = sheets[0];
        from.setStyle('A1', 'color', 'red');
        from.updateSelectionFromCoords(0, 0, 1, 0);
        from.copy();
        const to = sheets[1];
        to.updateSelectionFromCoords(0, 2, 4, 4);
        to.paste(0, 2, from.clipboard.data);
        expect(to.getData()).to.eql([
            ['Mazda', 2001, 2000, 1],
            ['Peugeot', 2010, 5000, '=B2+C2'],
            ['Mazda', '2001', 'Mazda', '2001'],
            ['Mazda', '2001', 'Mazda', '2001'],
        ]);
    });

    it('fix - u0000 is pasted, when the last cell ends in a tab', () => {
        const sheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: fixtureData(),
                },
            ],
        })[0];

        const pasteText = '0-0\t0-1\t0-2\t0-3\n1-0\t1-1\t1-2\t1-3\n2-0\t2-1\t2-2\t2-3\n3-0\t3-1\t3-2\t';
        sheet.updateSelectionFromCoords(0, 0, 0, 0);
        sheet.paste(sheet.selection.range![0], sheet.selection.range![1], pasteText);

        expect(sheet.getData()).to.eql([
            ['0-0', '0-1', '0-2', '0-3'],
            ['1-0', '1-1', '1-2', '1-3'],
            ['2-0', '2-1', '2-2', '2-3'],
            ['3-0', '3-1', '3-2', ''],
        ]);
    });

    it('paste lacked columns data', () => {
        const sheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: fixtureData(),
                },
            ],
        })[0];

        const pasteText = '0-0\t\n' + '1-0\t1-1\t1-2\t1-3\n' + '2-0\n' + '3-0\t3-1\t3-2\t';
        sheet.updateSelectionFromCoords(0, 0, 0, 0);
        sheet.paste(sheet.selection.range![0], sheet.selection.range![1], pasteText);

        expect(sheet.getData()).to.eql([
            ['0-0', '', '', ''],
            ['1-0', '1-1', '1-2', '1-3'],
            ['2-0', '', '', ''],
            ['3-0', '3-1', '3-2', ''],
        ]);
    });

    describe('onbeforepaste', () => {
        const pasteWith = (onbeforepaste: Jspreadsheet.SpreadsheetOptions['onbeforepaste']) => {
            const sheet = jspreadsheet(root, {
                worksheets: [{ minDimensions: [3, 3] }],
                onbeforepaste,
            })[0];
            sheet.updateSelectionFromCoords(0, 0, 0, 0);
            sheet.paste(0, 0, 'a\tb');
            return sheet;
        };

        it('pastes the text that it returns', () => {
            const sheet = pasteWith(() => 'x\ty\nz');

            expect(sheet.getData()).to.eql([
                ['x', 'y', ''],
                ['z', '', ''],
                ['', '', ''],
            ]);
        });

        it('pastes the data when it returns true', () => {
            const sheet = pasteWith(() => true);

            expect(sheet.getData()).to.eql([
                ['a', 'b', ''],
                ['', '', ''],
                ['', '', ''],
            ]);
        });

        it('pastes the rows of values that it returns', () => {
            const sheet = pasteWith(() => [['r']]);

            expect(sheet.getValue('A1')).to.equal('r');
            expect(sheet.getValue('B1')).to.equal('');
        });

        it('pastes the values of the { value } objects that it returns (issue #54)', () => {
            const sheet = pasteWith((instance, cells) => cells.map((row) => row.map((cell) => ({ value: cell.value.toUpperCase() }))));

            expect(sheet.getData()).to.eql([
                ['A', 'B', ''],
                ['', '', ''],
                ['', '', ''],
            ]);
        });

        it('cancels the paste when it returns false', () => {
            const sheet = pasteWith(() => false);

            expect(sheet.getData()).to.eql([
                ['', '', ''],
                ['', '', ''],
                ['', '', ''],
            ]);
        });
    });
});

describe('Copy and paste without a selection', () => {
    it('copies nothing and keeps the clipboard', () => {
        const events: string[] = [];
        const commands: string[] = [];
        const execCommand = document.execCommand;
        document.execCommand = (command) => {
            commands.push(command);
            return true;
        };

        try {
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            ['a', 'b'],
                            ['c', 'd'],
                        ],
                    },
                ],
                oncopy: () => {
                    events.push('oncopy');
                },
            })[0];

            worksheet.copy();
            worksheet.copy(true);

            expect(events).to.deep.equal([]);
            expect(commands).to.deep.equal([]);
            expect(worksheet.getData()).to.deep.equal([
                ['a', 'b'],
                ['c', 'd'],
            ]);
        } finally {
            document.execCommand = execCommand;
        }
    });

    it('pastes at the target cell', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ minDimensions: [3, 3] }] })[0];

        worksheet.paste(1, 1, 'x\ty\nz');

        expect(worksheet.getData()).to.deep.equal([
            ['', '', ''],
            ['', 'x', 'y'],
            ['', 'z', ''],
        ]);
        expect(worksheet.getSelection()).to.deep.equal([1, 1, 2, 2]);
    });
});

describe('Cut', () => {
    it('keeps the cells when oncopy cancels the cut', () => {
        const execCommand = document.execCommand;
        document.execCommand = () => true;

        try {
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: [['a', 'b']] }],
                oncopy: () => false,
            })[0];
            worksheet.updateSelectionFromCoords(0, 0, 1, 0);

            worksheet.copy(true);

            expect(worksheet.getData()).to.deep.equal([['a', 'b']]);
        } finally {
            document.execCommand = execCommand;
        }
    });

    it('clears the cells after a cut', () => {
        const execCommand = document.execCommand;
        document.execCommand = () => true;

        try {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a', 'b']] }] })[0];
            worksheet.updateSelectionFromCoords(0, 0, 0, 0);

            worksheet.copy(true);

            expect(worksheet.getData()).to.deep.equal([['', 'b']]);
            expect(worksheet.clipboard.data).to.equal('a');
        } finally {
            document.execCommand = execCommand;
        }
    });
});

describe('The styles of the copied cells', () => {
    const create = (options?: Partial<Jspreadsheet.SpreadsheetOptions>) =>
        jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['a', 'b'],
                        ['', ''],
                    ],
                    style: { A1: 'color:red', B1: 'color:blue' },
                },
            ],
            ...options,
        })[0];

    it('are kept when oncopy cancels a copy', () => {
        let cancel = false;
        const worksheet = create({ oncopy: () => (cancel ? false : undefined) });

        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.copy();
        const copied = worksheet.clipboard.data;

        cancel = true;
        worksheet.updateSelectionFromCoords(1, 0, 1, 0);
        worksheet.copy();

        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        worksheet.paste(0, 1, copied);

        expect(worksheet.getValueFromCoords(0, 1)).to.equal('a');
        expect(worksheet.getStyle('A2', 'color')).to.equal('red');
    });

    it('are kept when the data is downloaded', () => {
        const createObjectURL = URL.createObjectURL;
        URL.createObjectURL = () => 'blob:test';

        try {
            const worksheet = create();

            worksheet.updateSelectionFromCoords(0, 0, 0, 0);
            worksheet.copy();
            const copied = worksheet.clipboard.data;

            worksheet.download();

            worksheet.updateSelectionFromCoords(0, 1, 0, 1);
            worksheet.paste(0, 1, copied);

            expect(worksheet.getValueFromCoords(0, 1)).to.equal('a');
            expect(worksheet.getStyle('A2', 'color')).to.equal('red');
        } finally {
            URL.createObjectURL = createObjectURL;
        }
    });

    it('stay with their cells after a cell without a style, whose paste also replaces the style of the cell', () => {
        const worksheet = create();
        worksheet.resetStyle({ A1: '' });
        worksheet.setStyle('A2', 'color', 'green');

        worksheet.updateSelectionFromCoords(0, 0, 1, 0);
        worksheet.copy();
        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        worksheet.paste(0, 1, worksheet.clipboard.data);

        expect(worksheet.getStyle('A2', 'color')).to.equal('');
        expect(worksheet.getStyle('B2', 'color')).to.equal('blue');

        worksheet.undo();
        expect(worksheet.getStyle('A2', 'color')).to.equal('green');
        expect(worksheet.getStyle('B2', 'color')).to.equal('');

        worksheet.redo();
        expect(worksheet.getStyle('A2', 'color')).to.equal('');
        expect(worksheet.getStyle('B2', 'color')).to.equal('blue');
    });

    it('stay with their cells when the paste leaves out the columns after the last one', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['a', 'b', ''],
                        ['c', 'd', ''],
                    ],
                    style: { A1: 'color:red', B1: 'color:blue', A2: 'color:green', B2: 'color:pink' },
                    allowInsertColumn: false,
                },
            ],
        });

        worksheet.updateSelectionFromCoords(0, 0, 1, 1);
        worksheet.copy();
        worksheet.updateSelectionFromCoords(2, 0, 2, 0);
        worksheet.paste(2, 0, worksheet.clipboard.data);

        expect(worksheet.getStyle('C1', 'color')).to.equal('red');
        expect(worksheet.getStyle('C2', 'color')).to.equal('green');
    });
});

describe('The clipboard', () => {
    const create = () =>
        jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['a', 'b'],
                        ['c', 'd'],
                    ],
                    style: { A1: 'color:red' },
                },
            ],
        })[0];

    it('is empty before the first copy', () => {
        const worksheet = create();

        expect(worksheet.clipboard.data).to.equal('');
        expect(worksheet.clipboard.hash).to.equal(null);
        expect(worksheet.clipboard.style).to.deep.equal([]);
        expect(worksheet.clipboard.matches('')).to.equal(false);
    });

    it('keeps the text and the styles of a copy', () => {
        const commands: string[] = [];
        const execCommand = document.execCommand;
        document.execCommand = (command) => {
            commands.push(command);
            return true;
        };

        try {
            const worksheet = create();

            worksheet.updateSelectionFromCoords(0, 0, 1, 0);
            worksheet.copy();

            expect(commands).to.deep.equal(['copy']);
            expect(worksheet.clipboard.textarea.value).to.equal('a\tb');
            expect(worksheet.clipboard.data).to.equal('a\tb');
            expect(worksheet.clipboard.style.length).to.equal(2);
            expect(worksheet.clipboard.style[0]).to.include('color: red');
            expect(worksheet.clipboard.matches('a\tb')).to.equal(true);
            expect(worksheet.clipboard.matches('a\tc')).to.equal(false);
        } finally {
            document.execCommand = execCommand;
        }
    });

    it('draws the border around the copied cells until the next paste', () => {
        const worksheet = create();
        const cell = (x: number, y: number) => worksheet.records[y][x].element;

        worksheet.updateSelectionFromCoords(0, 0, 1, 0);
        worksheet.copy();

        expect(cell(0, 0).classList.contains('copying')).to.equal(true);
        expect(cell(0, 0).classList.contains('copying-left')).to.equal(true);
        expect(cell(1, 0).classList.contains('copying-right')).to.equal(true);
        expect(cell(0, 1).classList.contains('copying')).to.equal(false);

        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        worksheet.paste(0, 1, worksheet.clipboard.data);

        expect(root.querySelectorAll('.copying').length).to.equal(0);
        expect(worksheet.getStyle('A2', 'color')).to.equal('red');
    });

    it('is the textarea that the worksheet labels', () => {
        const worksheet = create();

        expect(worksheet.content.contains(worksheet.clipboard.textarea)).to.equal(true);
        // jsdom does not reflect ariaHidden to the attribute
        expect(worksheet.clipboard.textarea.ariaHidden).to.equal('true');
        expect(worksheet.clipboard.textarea.tabIndex).to.equal(-1);
    });

    it('is not shared between worksheets', async () => {
        const worksheets = jspreadsheet(root, {
            worksheets: [{ data: [['A']] }, { data: [['B']] }],
        });

        // The worksheets after the first are built asynchronously
        await new Promise((resolve) => setTimeout(resolve));

        worksheets[0].updateSelectionFromCoords(0, 0, 0, 0);
        worksheets[0].copy();

        expect(worksheets[0].clipboard.data).to.equal('A');
        expect(worksheets[1].clipboard.data).to.equal('');
        expect(worksheets[0].clipboard).to.not.equal(worksheets[1].clipboard);
    });
});

describe('Download', () => {
    const getDownload = (worksheet: Worksheet, ...args: Parameters<Worksheet['download']>) => {
        const createObjectURL = URL.createObjectURL;
        let blob: Blob | null = null;
        URL.createObjectURL = (b: Blob) => {
            blob = b;
            return 'blob:test';
        };
        try {
            worksheet.download(...args);
        } finally {
            URL.createObjectURL = createObjectURL;
        }
        // The Blob of jsdom has no text method. The download starts with a byte order mark.
        return new Promise<string>((resolve) => {
            const reader = new window.FileReader();
            // readAsText gives a string
            reader.onload = () => resolve((reader.result as string).replace(/^\uFEFF/, ''));
            reader.readAsText(blob!);
        });
    };

    it('downloads the data with the headers and the nested headers', async () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['a', 'b,c'],
                        ['say "hi"', 2],
                    ],
                    columns: [{ title: 'One' }, { title: 'Two' }],
                    nestedHeaders: [[{ title: 'Both', colspan: 2 }]],
                    csvDelimiter: ',',
                },
            ],
        })[0];

        expect(await getDownload(worksheet, true)).to.equal('Both,\r\nOne,Two\r\na,"b,c"\r\n"say ""hi""",2');
        expect(await getDownload(worksheet)).to.equal('a,"b,c"\r\n"say ""hi""",2');
    });

    it('downloads the shown values when processed', async () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [[1, '=A1+1']] }],
        })[0];

        expect(await getDownload(worksheet, false, false)).to.equal('1\t=A1+1');
        expect(await getDownload(worksheet, false, true)).to.equal('1\t2');
    });
});

describe('onpaste', () => {
    for (const [name, options, [x, y], text, cells] of [
        ['of a paste without hidden cells', {}, [1, 1], 'a\tb\nc\td', ['B2 a', 'C2 b', 'B3 c', 'C3 d']],
        ['after a hidden column', { columns: [{}, { type: 'hidden' }, {}, {}] }, [0, 0], 'a\tb\nc\td', ['A1 a', 'C1 b', 'A2 c', 'C2 d']],
        ['after a hidden row', { hidden: 1 }, [0, 0], 'a\nb', ['A1 a', 'A3 b']],
        ['after a merged range', { mergeCells: { A1: [2, 1] } }, [0, 0], 'a\tb', ['A1 a', 'C1 b']],
        ['of a text with empty values for a merged range', { mergeCells: { A1: [2, 1] } }, [0, 0], 'a\t\tb', ['A1 a', 'C1 b']],
        ['that the paste adds', {}, [3, 2], 'a\tb\nc\td', ['D3 a', 'E3 b', 'D4 c', 'E4 d']],
        ['without the values that have no column', { allowInsertColumn: false }, [3, 0], 'a\tb\nc\td', ['D1 a', 'D2 c']],
    ] as [string, { hidden?: number }, [number, number], string, string[]][]) {
        it(`gets the cells ${name}`, () => {
            const events: string[][] = [];
            const { hidden, ...shared } = options;
            const [worksheet] = jspreadsheet(root, {
                worksheets: [{ minDimensions: [4, 3], ...shared }],
                onpaste: (instance, pasted) => {
                    events.push(pasted.map(({ x: column, y: row, value }) => `${jspreadsheet.helpers.getCellNameFromCoords(column, row)} ${value}`));
                    for (const item of pasted) {
                        expect(instance.getValueFromCoords(item.x, item.y)).to.equal(item.value);
                    }
                },
            });
            if (hidden !== undefined) {
                worksheet.hideRow(hidden);
            }
            worksheet.paste(x, y, text);
            expect(events).to.eql([cells]);
        });
    }
});

describe('onpaste with a handler that changes the worksheet', () => {
    for (const [name, change, cells, at] of [
        ['moves the cell', (worksheet: Worksheet) => worksheet.insertColumn(1, 0, true), ['C2 x', 'B3 y'], 1],
        ['moves the cells before the second change', (worksheet: Worksheet) => worksheet.insertRow(1, 0, true), ['B3 x', 'B4 y'], 2],
        ['deletes the cell', (worksheet: Worksheet) => worksheet.deleteRow(1), ['B3 y'], 1],
        [
            'calls setData',
            (worksheet: Worksheet) =>
                worksheet.setData([
                    ['a', 'b'],
                    ['c', 'd'],
                    ['e', 'f'],
                    ['g', 'h'],
                ]),
            ['B2 x', 'B3 y'],
            1,
        ],
    ] as [string, (worksheet: Worksheet) => void, string[], number][]) {
        it(`names the cells that have the values after a handler ${name}`, () => {
            const items: string[] = [];
            let count = 0;
            const [worksheet] = jspreadsheet(root, {
                worksheets: [{ minDimensions: [2, 4] }],
                onbeforechange: (instance) => {
                    if (++count === at) {
                        change(instance as Worksheet);
                    }
                },
                onpaste: (instance, pasted) => {
                    for (const { x, y, value } of pasted) {
                        items.push(`${jspreadsheet.helpers.getCellNameFromCoords(x, y)} ${value}`);
                        expect(instance.getValueFromCoords(x, y)).to.equal(value);
                    }
                },
            });
            worksheet.paste(1, 1, 'x\ny');
            expect(items).to.eql(cells);
        });
    }

    it('follows the cells that move after a handler calls setData', () => {
        const items: string[] = [];
        let count = 0;
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ minDimensions: [3, 3] }],
            onbeforechange: (instance) => {
                count++;
                if (count === 1) {
                    instance.setData([
                        ['a', 'b', 'c'],
                        ['d', 'e', 'f'],
                    ]);
                } else if (count === 3) {
                    instance.insertRow(1, 0, true);
                }
            },
            onpaste: (instance, pasted) => void items.push(...pasted.map(({ x, y, value }) => `${jspreadsheet.helpers.getCellNameFromCoords(x, y)} ${value}`)),
        });
        worksheet.paste(0, 0, '1\t2\t3');
        expect(items).to.eql(['A2 1', 'B2 2', 'C2 3']);
        expect(worksheet.getRowData(1)).to.eql(['1', '2', '3']);
    });

    it('names the first cell of a merged range outside the window of the row source mode', () => {
        const items: string[] = [];
        const [worksheet] = jspreadsheet(root, {
            worksheets: [
                {
                    rowSource: { count: 200, row: (y) => [`a${y}`, `b${y}`, `c${y}`, `d${y}`] },
                    columns: [{}, { type: 'hidden' }, {}, {}],
                    tableOverflow: true,
                    mergeCells: { B150: [2, 1] },
                },
            ],
            onpaste: (instance, pasted) => void items.push(...pasted.map(({ x, y, value }) => `${jspreadsheet.helpers.getCellNameFromCoords(x, y)} ${value}`)),
        });
        worksheet.paste(0, 149, '1\t2\t3');
        expect(items).to.eql(['A150 1', 'B150 2', 'D150 3']);
    });
});

describe('Paste in a calendar column', () => {
    it('reads a date with the format of the column that gets the value, not of the column at its position in the text', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [['', '', '']],
                    columns: [
                        { type: 'calendar', options: { format: 'DD/MM/YYYY' } },
                        { type: 'text' },
                        { type: 'calendar', options: { format: 'DD/MM/YYYY' } },
                    ],
                },
            ],
        })[0];

        worksheet.paste(1, 0, '25/12/2024\t25/12/2024');

        expect(worksheet.getValueFromCoords(1, 0)).to.equal('25/12/2024');
        expect(worksheet.getValueFromCoords(2, 0)).to.match(/^2024-12-25/);
    });
});

describe('The undo of a paste', () => {
    it('gives a read-only cell its style back in the undo', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a', 'b']], style: { A1: 'color: red;' } }] })[0];
        worksheet.setReadOnly('B1', true);
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.copy();
        worksheet.updateSelectionFromCoords(1, 0, 1, 0);
        const before = worksheet.getStyle('B1');

        worksheet.paste(1, 0, worksheet.clipboard.data);
        expect(worksheet.getStyle('B1')).to.contain('color: red');

        worksheet.undo();
        expect(worksheet.getStyle('B1')).to.equal(before);
        worksheet.redo();
        expect(worksheet.getStyle('B1')).to.contain('color: red');
    });
});

describe('The paste of empty cells', () => {
    const load = () =>
        jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['a', 'x'],
                        ['', 'y'],
                        ['', 'z'],
                    ],
                },
            ],
        })[0];

    // The clipboard of a browser has \n as the line break on most systems
    function copyAndPaste(worksheet: Worksheet, from: [number, number, number, number], lineBreak: string) {
        worksheet.updateSelectionFromCoords(...from);
        worksheet.copy();
        const text = worksheet.clipboard.textarea.value.replace(/\r?\n/g, lineBreak);
        worksheet.updateSelectionFromCoords(1, 0, 1, 0);
        worksheet.paste(1, 0, text);
        return worksheet.getColumnData(1);
    }

    for (const lineBreak of ['\n', '\r\n']) {
        it(`pastes each copied cell, with the line break ${JSON.stringify(lineBreak)}`, () => {
            expect(copyAndPaste(load(), [0, 1, 0, 1], lineBreak)).to.eql(['', 'y', 'z']);
            expect(copyAndPaste(load(), [0, 1, 0, 2], lineBreak)).to.eql(['', '', 'z']);
            expect(copyAndPaste(load(), [0, 0, 0, 2], lineBreak)).to.eql(['a', '', '']);
        });

        it(`pastes the styles of two copied rows, with the line break ${JSON.stringify(lineBreak)}`, () => {
            const worksheet = load();
            worksheet.setStyle('A2', 'color', 'red');
            copyAndPaste(worksheet, [0, 0, 0, 1], lineBreak);
            expect(worksheet.getStyle('B2', 'color')).to.equal('red');
        });
    }

    it('puts a line break on the clipboard for an empty cell, so that the text of the last copy goes', () => {
        const worksheet = load();
        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        worksheet.copy();
        expect(worksheet.clipboard.textarea.value).to.match(/^\r?\n$/);
        expect(worksheet.clipboard.data).to.equal('');
    });

    it('changes nothing when the clipboard has no text, such as with an image', () => {
        const worksheet = load();
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        expect(worksheet.clipboard.paste(0, 0, '')).to.equal(false);
        expect(worksheet.getColumnData(0)).to.eql(['a', '', '']);
        expect(worksheet.history.canUndo()).to.equal(false);
    });

    it('keeps the cell when an image is pasted after the copy of an empty cell', async () => {
        const worksheet = load();
        await new Promise((resolve) => setTimeout(resolve));
        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        worksheet.copy();
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        const event = Object.assign(new Event('paste', { bubbles: true, cancelable: true }), { clipboardData: { getData: () => '' } });
        worksheet.getCell('A1').dispatchEvent(event);
        expect(event.defaultPrevented).to.equal(true);
        expect(worksheet.getValue('A1')).to.equal('a');
    });

    it('pastes each copied cell in another worksheet', () => {
        const from = load();
        const element = document.body.appendChild(document.createElement('div'));
        const to = jspreadsheet(element, {
            worksheets: [{ data: [['x'], ['y'], ['z'], ['last']] }],
        })[0];
        for (const [first, pasted] of [
            [0, ['a', '', '', 'last']],
            [1, ['', '', 'z', 'last']],
        ] as const) {
            from.updateSelectionFromCoords(0, first, 0, 2);
            from.copy();
            to.updateSelectionFromCoords(0, 0, 0, 0);
            to.paste(0, 0, from.clipboard.textarea.value);
            expect(to.getColumnData(0)).to.eql(pasted);
            to.undo();
        }
        jspreadsheet.destroy(element as unknown as Jspreadsheet.JspreadsheetInstanceElement);
        element.remove();
    });

    for (const [name, column, value, shown] of [
        ['a mask', { type: 'numeric', mask: '$ #,##0.00' }, 5, '$ 5.00'],
        ['a formula', {}, '=1+1', '2'],
        ['a dropdown', { type: 'dropdown', source: [{ id: '1', name: 'One' }] }, '1', 'One'],
        ['the character &', {}, 'a & b', 'a & b'],
    ] as const) {
        it(`pastes each copied cell when the first one has ${name}`, () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            [value, 'x'],
                            ['', 'y'],
                            ['', 'z'],
                        ],
                        columns: [{ ...column } as Jspreadsheet.Column, {}],
                    },
                ],
            })[0];
            expect(copyAndPaste(worksheet, [0, 0, 0, 2], '\n')).to.eql([shown, '', '']);
        });
    }

    for (const [name, column, value] of [
        ['a square of a color', { type: 'color', render: 'square' }, '#ff0000'],
        ['an image', { type: 'image' }, 'data:image/gif;base64,R0lGODlhAQABAAAAACw='],
    ] as const) {
        it(`pastes the value of a cell that shows ${name}`, () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: [[value, ''], ['']], columns: [{ ...column }, {}] }] })[0];
            expect(copyAndPaste(worksheet, [0, 0, 0, 0], '\n')[0]).to.equal(value);
        });
    }

    for (const [name, columns, text] of [
        ['a square of a color', [{ type: 'color', render: 'square' }, {}, {}], 'true\ttrue'],
        ['a square of a color over a hidden column', [{ type: 'hidden' }, { type: 'color', render: 'square' }, {}], 'true'],
        ['a checkbox', [{ type: 'checkbox' }, {}, {}], 'true\ttrue'],
    ] as [string, Jspreadsheet.Column[], string][]) {
        it(`copies no HTML for a merged range that shows ${name}`, () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: [['true', '', '']], columns, mergeCells: { A1: [2, 1] } }] })[0];
            worksheet.updateSelectionFromCoords(0, 0, 0, 0);
            worksheet.copy();
            expect(worksheet.clipboard.textarea.value).to.equal(text);
        });
    }

    it('copies the text of a merged range over an html column, and the HTML of an image column with a render function', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [
                {
                    data: [['a & b', '', 'x.png']],
                    columns: [
                        {},
                        { type: 'html' },
                        {
                            type: 'image',
                            render: (td) => {
                                (td as HTMLElement).innerHTML = '<b>x</b>';
                            },
                        },
                    ],
                    mergeCells: { A1: [2, 1] },
                },
            ],
        });
        worksheet.updateSelectionFromCoords(0, 0, 2, 0);
        worksheet.copy();
        expect(worksheet.clipboard.textarea.value).to.equal('a & b\ta & b\t<b>x</b>');
    });

    it('keeps the checked cell when a merged range of a radio column is pasted', () => {
        for (const [target, checked] of [
            [0, 0],
            [2, 2],
        ]) {
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: [[true], [false], [false], [false], [false]], columns: [{ type: 'radio' }], mergeCells: { A1: [1, 2] } }],
            })[0];
            worksheet.updateSelectionFromCoords(0, 0, 0, 0);
            worksheet.copy();
            const text = worksheet.clipboard.textarea.value;
            expect(text).to.match(/^true\r?\nfalse$/);
            worksheet.updateSelectionFromCoords(0, target, 0, target);
            worksheet.paste(0, target, text);
            expect(worksheet.getColumnData(0).indexOf(true)).to.equal(checked);
        }
    });

    it('pastes the empty rows at the end of a text of another application', () => {
        const worksheet = load();
        worksheet.paste(1, 0, 'q\r\n\r\n');
        expect(worksheet.getColumnData(1)).to.eql(['q', '', 'z']);
        worksheet.paste(1, 2, 'r\r\n');
        expect(worksheet.getColumnData(1)).to.eql(['q', '', 'r']);
    });

    it('pastes each copied cell when oncopy adds a row to the text', () => {
        const worksheet = load();
        worksheet.parent.config.oncopy = (instance, range, text) => `title\n${text}`;
        expect(copyAndPaste(worksheet, [0, 0, 0, 1], '\n')).to.eql(['title', 'a', '']);
    });

    it('pastes the text that oncopy gives with its own line breaks', () => {
        const worksheet = load();
        worksheet.parent.config.oncopy = () => 'p\n';
        expect(copyAndPaste(worksheet, [0, 0, 0, 2], '\n')).to.eql(['p', 'y', 'z']);
    });

    it('pastes only the rows that oncopy leaves in the text', () => {
        const worksheet = load();
        worksheet.parent.config.oncopy = (instance, range, text) => text.replace(/(\r\n)+$/, '\r\n');
        expect(copyAndPaste(worksheet, [0, 0, 0, 1], '\n')).to.eql(['a', 'y', 'z']);
    });

    it('puts a line break on the clipboard for an empty text of oncopy in the row source mode', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ columns: [{}], tableOverflow: true, rowSource: { count: 2, row: (y) => [`a${y}`] } }],
            oncopy: () => '',
        })[0];
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.copy();
        worksheet.paste(0, 1, worksheet.clipboard.textarea.value);
        expect(worksheet.getValue('A2')).to.equal('');
    });

    it('leaves the clipboard to oncopy in the row source mode', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ columns: [{}], tableOverflow: true, rowSource: { count: 2, row: (y) => [`a${y}`] } }],
            oncopy: () => undefined,
        })[0];
        worksheet.clipboard.textarea.value = 'before';
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.copy();
        expect(worksheet.clipboard.textarea.value).to.equal('before');
    });

    it('clears a cell for the line break of an empty cell of another application, or for an empty text of onbeforepaste', () => {
        const worksheet = load();
        worksheet.paste(0, 0, '\r\n');
        expect(worksheet.getValue('A1')).to.equal('');
        worksheet.parent.config.onbeforepaste = () => '';
        worksheet.paste(1, 0, 'text');
        expect(worksheet.getValue('B1')).to.equal('');
    });
});

describe('The paste over merged ranges (issue #330)', () => {
    const names = () => Array.from({ length: 4 }, (_, y) => ['a', 'b', 'c', 'd'].map((column) => `${column}${y + 1}`));

    function copyAndPaste(worksheet: Worksheet, from: [number, number, number, number], to: [number, number, number, number], own: boolean) {
        worksheet.updateSelectionFromCoords(...from);
        worksheet.copy();
        worksheet.updateSelectionFromCoords(...to);
        // The browser gives the text of the clipboard, and worksheet.paste also takes the data of the copy
        worksheet.paste(to[0], to[1], own ? worksheet.clipboard.data : worksheet.clipboard.textarea.value);
    }

    for (const own of [true, false]) {
        for (const [name, mergeCells, selection, hide] of [
            ['a range of columns', { A1: [2, 1] }, [0, 0, 2, 0]],
            ['only a range', { A1: [2, 2] }, [0, 0, 1, 1]],
            ['a range of rows in the first column', { A1: [1, 2] }, [0, 0, 2, 2]],
            ['a range of rows in another column', { B1: [1, 2] }, [0, 0, 2, 2]],
            ['a range at the last column and row', { C3: [2, 2] }, [1, 1, 3, 3]],
            ['two ranges', { A1: [3, 2], B3: [2, 1] }, [0, 0, 3, 3]],
            ['a range with a hidden column', { A1: [3, 1] }, [0, 0, 3, 1], (worksheet: Worksheet) => worksheet.hideColumn(1)],
            ['a range whose first column is hidden', { B1: [2, 1] }, [0, 0, 3, 1], (worksheet: Worksheet) => worksheet.hideColumn(1)],
            ['a range with a hidden row', { A1: [1, 3] }, [0, 0, 1, 3], (worksheet: Worksheet) => worksheet.hideRow(1)],
            ['a range whose first row is hidden', { B2: [1, 2] }, [0, 0, 1, 3], (worksheet: Worksheet) => worksheet.hideRow(1)],
        ] as [string, Record<string, [number, number]>, [number, number, number, number], ((worksheet: Worksheet) => void)?][]) {
            it(`changes nothing when ${name} is pasted on itself, with the ${own ? 'data' : 'text'} of the copy`, () => {
                const [worksheet] = jspreadsheet(root, { worksheets: [{ data: names(), mergeCells }] });
                hide?.(worksheet);
                worksheet.setStyle('C3', 'color', 'red');
                const before = worksheet.getData();
                copyAndPaste(worksheet, selection, selection, own);
                expect(worksheet.getData()).to.eql(before);
                expect(['D3', 'C4', 'C2'].filter((cell) => !mergeCells.C3 && (worksheet.getStyle(cell) as string).includes('red'))).to.eql([]);
            });
        }
    }

    it('keeps the checked radio of a merged range that is pasted on itself', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: [[false], [true], [false]], columns: [{ type: 'radio' }], mergeCells: { A2: [1, 2] } }],
        });
        copyAndPaste(worksheet, [0, 1, 0, 2], [0, 1, 0, 2], false);
        expect(worksheet.getData()).to.eql([[false], [true], [false]]);
    });

    it('fills a merged range with one value, and not the cells next to it', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: names(), mergeCells: { A1: [2, 2] } }] });
        worksheet.updateSelectionFromCoords(0, 0, 1, 1);
        worksheet.paste(0, 0, 'x');
        const expected = names();
        [expected[0][0], expected[0][1], expected[1][0], expected[1][1]] = ['x', '', '', ''];
        expect(worksheet.getData()).to.eql(expected);
    });

    it('fills a selection with hidden cells, and not the cells after it', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: names() }] });
        worksheet.hideColumn(1);
        worksheet.hideRow(1);
        worksheet.updateSelectionFromCoords(0, 0, 2, 2);
        worksheet.paste(0, 0, 'x');
        const expected = names();
        for (const [x, y] of [
            [0, 0],
            [2, 0],
            [0, 2],
            [2, 2],
        ]) {
            expected[y][x] = 'x';
        }
        expect(worksheet.getData()).to.eql(expected);
    });

    for (const [name, mergeCells, text, expected] of [
        // Another spreadsheet application has an empty value for a covered cell
        ['leaves out the empty values of covered cells', { A1: [2, 1] }, 'x\t\ty', ['x', '', 'y', 'd1']],
        ['puts a value after a range that has a value already', { A1: [2, 1] }, 'x\ty', ['x', '', 'y', 'd1']],
        ['adds a column for a value after the last range', { C1: [2, 1] }, 'w\tx\ty\tz', ['w', 'x', 'y', '', 'z']],
    ] as [string, Record<string, [number, number]>, string, string[]][]) {
        it(`${name} in a text of another application`, () => {
            const [worksheet] = jspreadsheet(root, { worksheets: [{ data: names(), mergeCells }] });
            worksheet.paste(0, 0, text);
            expect(worksheet.getRowData(0)).to.eql(expected);
        });
    }

    it('keeps the value of a range of rows when the next row of the text has another value for it', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: names(), mergeCells: { B1: [1, 2] } }] });
        worksheet.paste(0, 0, 'x\t1\tu\ny\t2\tz');
        expect(worksheet.getData().slice(0, 2)).to.eql([
            ['x', '1', 'u', 'd1'],
            ['y', '', 'z', 'd2'],
        ]);
    });

    it('leaves out the values after the last column or row that cannot be added', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: names(), mergeCells: { C3: [2, 2] }, allowInsertColumn: false, allowInsertRow: false }],
        });
        worksheet.paste(2, 2, 'x\ty\nz');
        expect(worksheet.getValue('C3')).to.equal('x');
        expect(worksheet.getData().map((row) => row.length)).to.eql([4, 4, 4, 4]);
        worksheet.undo();
        expect(worksheet.getValue('C3')).to.equal('c3');
    });

    it('leaves out the empty values of covered cells in the row source mode', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [
                {
                    columns: [{}, {}, {}],
                    tableOverflow: true,
                    mergeCells: { A1: [2, 2] },
                    rowSource: { count: 4, row: (y) => [`a${y + 1}`, `b${y + 1}`, `c${y + 1}`] },
                },
            ],
        });
        worksheet.paste(0, 0, 'x\t\ty\n\t\tz');
        expect(['A1', 'C1', 'C2', 'A3', 'C3'].map((cell) => worksheet.getCell(cell)!.textContent)).to.eql(['x', 'y', 'z', 'a3', 'c3']);
    });
});

describe('A paste next to a merged range that starts before it (issue #330)', () => {
    const names = () => ['1', '2', '3', '4', '5'].map((y) => ['a', 'b', 'c', 'd'].map((x) => x + y));

    it('keeps the value of a range that starts above or to the left for an empty value', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: names(), mergeCells: { B1: [1, 2], A4: [2, 1] } }] });
        worksheet.paste(0, 1, 'x\t\tz');
        expect(worksheet.getData().slice(0, 2)).to.eql([
            ['a1', 'b1', 'c1', 'd1'],
            ['x', '', 'z', 'd2'],
        ]);
        worksheet.paste(1, 2, 'x\n\nz');
        expect(worksheet.getColumnData(0)).to.eql(['a1', 'x', 'a3', 'a4', 'a5']);
        expect(worksheet.getColumnData(1)).to.eql(['b1', '', 'x', '', 'z']);
    });

    it('keeps the value of the range for the covered cell of a copy', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: names(), mergeCells: { B1: [1, 2], A4: [2, 1] } }] });
        worksheet.updateSelectionFromCoords(0, 3, 1, 3);
        worksheet.copy();
        worksheet.paste(0, 1, worksheet.clipboard.textarea.value);
        expect(worksheet.getData().slice(0, 2)).to.eql([
            ['a1', 'b1', 'c1', 'd1'],
            ['a4', '', 'c2', 'd2'],
        ]);
    });

    it('writes to a range whose first column or row is hidden, also in the row source mode', () => {
        for (const options of [
            { data: names() },
            { tableOverflow: true, minDimensions: [4, 1] as [number, number], rowSource: { count: 5, row: (y: number) => names()[y] } },
        ]) {
            const [worksheet] = jspreadsheet(root, { worksheets: [{ ...options, mergeCells: { B1: [2, 1], A2: [1, 2] } }] });
            worksheet.hideColumn(1);
            worksheet.hideRow(1);
            worksheet.paste(0, 0, 'X\tY\nZ');
            expect(worksheet.getValue('B1')).to.equal('Y');
            expect(worksheet.getValue('A2')).to.equal('Z');
            expect(worksheet.getValue('C1')).to.not.equal('Y');
            root.innerHTML = '';
        }
    });
});

describe('A paste with the keyboard over an area with merged ranges (issue #330)', () => {
    const names = (columns = 3, rows = 3) => Array.from({ length: rows }, (_, y) => Array.from({ length: columns }, (_, x) => 'abcd'[x] + (y + 1)));

    /** Select the cells and paste the text as Ctrl+V does, or the text of a copy of the cells. */
    async function press(
        options: Jspreadsheet.WorksheetOptions,
        selection: [number, number, number, number],
        text?: string,
        prepare?: (worksheet: Worksheet) => void
    ) {
        const [worksheet] = jspreadsheet(root, { worksheets: [options] });
        // The document listeners attach a microtask after creation
        await new Promise((resolve) => setTimeout(resolve));
        prepare?.(worksheet);
        worksheet.updateSelectionFromCoords(...selection);
        worksheet.copy();
        const data = text ?? worksheet.clipboard.textarea.value;
        const event = Object.assign(new Event('paste', { bubbles: true, cancelable: true }), { clipboardData: { getData: () => data } });
        document.body.dispatchEvent(event);
        return worksheet;
    }

    for (const hide of ['type', 'hideColumn']) {
        it(`does not write in a column that is hidden by ${hide} and that a merged range adds to the area`, async () => {
            const sheet = (): Jspreadsheet.WorksheetOptions => ({
                data: names(),
                columns: [hide === 'type' ? { type: 'hidden' } : {}, {}, {}],
                mergeCells: { A2: [2, 1] },
            });
            const prepare = (worksheet: Worksheet) => void (hide === 'hideColumn' && worksheet.hideColumn(0));
            expect((await press(sheet(), [1, 0, 1, 2], '1\n2\n3', prepare)).getData()).to.eql([
                ['a1', '1', 'c1'],
                ['2', '', 'c2'],
                ['a3', '3', 'c3'],
            ]);
            root.innerHTML = '';
            expect((await press(sheet(), [1, 0, 2, 2], '1\tx\n2\ty\n3\tz', prepare)).getData()).to.eql([
                ['a1', '1', 'x'],
                ['2', '', 'y'],
                ['a3', '3', 'z'],
            ]);
            root.innerHTML = '';
            expect((await press(sheet(), [1, 0, 1, 2], undefined, prepare)).getData()).to.eql([
                ['a1', 'b1', 'c1'],
                ['a2', '', 'c2'],
                ['a3', 'b3', 'c3'],
            ]);
        });
    }

    it('does not write in a hidden row that a merged range adds to the area', async () => {
        const worksheet = await press({ data: names(), mergeCells: { B1: [1, 2] } }, [0, 1, 2, 1], '1\t2\t3', (sheet) => sheet.hideRow(0));
        expect(worksheet.getData()).to.eql([
            ['a1', '2', 'c1'],
            ['1', '', '3'],
            ['a3', 'b3', 'c3'],
        ]);
    });

    it('gives each value its column when the first column of the range is hidden', async () => {
        const options = { data: [['m', '', 'c', 'd']], columns: [{ type: 'hidden' as const }, {}, {}, {}], mergeCells: { A1: [2, 1] as [number, number] } };
        expect((await press(options, [1, 0, 1, 0], '1\t\t2')).getData()).to.eql([['1', '', '', '2']]);
    });

    it('changes nothing when a range with a hidden first column or row and an empty cell after it is pasted on itself', async () => {
        const row = ['a', 'b', 'm', '', '', 'f'];
        expect((await press({ data: [[...row]], mergeCells: { C1: [2, 1] } }, [2, 0, 5, 0], undefined, (sheet) => sheet.hideColumn(2))).getData()).to.eql([
            row,
        ]);
        root.innerHTML = '';
        const column = [['m'], [''], [''], ['d']];
        expect(
            (await press({ data: structuredClone(column), mergeCells: { A1: [1, 2] } }, [0, 0, 0, 3], undefined, (sheet) => sheet.hideRow(0))).getData()
        ).to.eql(column);
    });

    for (const [name, selection] of [
        ['above', [0, 0, 1, 0]],
        ['below', [0, 1, 1, 1]],
        ['from the last cell to the first one', [1, 1, 0, 1]],
    ] as [string, [number, number, number, number]][]) {
        it(`fills each cell of the area that a merged range grows, with a selection ${name}`, async () => {
            expect((await press({ data: names(), mergeCells: { B1: [1, 2] } }, selection, 'x')).getData()).to.eql([
                ['x', 'x', 'c1'],
                ['x', '', 'c2'],
                ['a3', 'b3', 'c3'],
            ]);
        });
    }

    it('does not repeat the values over one merged range', async () => {
        expect((await press({ data: names(), mergeCells: { A1: [2, 1] } }, [0, 0, 0, 0], '1\n2')).getData()).to.eql([
            ['1', '', 'c1'],
            ['2', 'b2', 'c2'],
            ['a3', 'b3', 'c3'],
        ]);
    });

    it('grows the area over a merged range that only another range touches', async () => {
        const worksheet = await press({ data: names(), mergeCells: { A1: [2, 1], B2: [2, 1] } }, [2, 1, 2, 0]);
        expect(worksheet.selection.bounds).to.eql([0, 0, 2, 1]);
        expect(worksheet.getData()).to.eql([
            ['a1', '', 'c1'],
            ['a2', 'b2', ''],
            ['a3', 'b3', 'c3'],
        ]);
    });

    it('writes to a merged range that starts beside the selection in the row source mode', async () => {
        const changes: unknown[] = [];
        const [worksheet] = jspreadsheet(root, {
            worksheets: [
                {
                    columns: [{}, {}, {}],
                    tableOverflow: true,
                    mergeCells: { A2: [2, 1], C2: [1, 2] },
                    rowSource: { count: 5, row: (y) => names(3, 5)[y] },
                },
            ],
            onchange: (instance, cell, x, y, value) => changes.push([Number(x), Number(y), value]),
        });
        await new Promise((resolve) => setTimeout(resolve));
        worksheet.updateSelectionFromCoords(2, 0, 1, 1);
        const event = Object.assign(new Event('paste', { bubbles: true, cancelable: true }), { clipboardData: { getData: () => 'x' } });
        document.body.dispatchEvent(event);
        expect(changes).to.eql([
            [0, 0, 'x'],
            [1, 0, 'x'],
            [2, 0, 'x'],
            [0, 1, 'x'],
            [2, 1, 'x'],
            [0, 2, 'x'],
            [1, 2, 'x'],
        ]);
    });

    it('inserts the missing rows and columns at once when the text has values for the covered cells', async () => {
        const merges = Object.fromEntries([1, 3, 5].map((y) => [`A${y}`, [1, 2] as [number, number]]));
        const worksheet = await press(
            { data: names(2, 6), mergeCells: merges },
            [0, 0, 0, 0],
            ['1', '2', '3', '4', '5', '6'].map((y) => `t${y}\tu${y}`).join('\n')
        );
        expect(worksheet.getColumnData(0)).to.eql(['t1', '', 't2', '', 't3', '', 't4', 't5', 't6']);
        // The insert and the paste
        expect(worksheet.history.records.length).to.equal(2);
        root.innerHTML = '';
        const wide = await press({ data: [['a', '', 'c', '']], mergeCells: { A1: [2, 1], C1: [2, 1] } }, [0, 0, 0, 0], '1\t2\t3\t4');
        expect(wide.getData()).to.eql([['1', '', '2', '', '3', '4']]);
        expect(wide.history.records.length).to.equal(2);
    });
});

describe('The rows that an onbeforepaste handler gives', () => {
    it('are all pasted when the text was repeated to fill the selection', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: [['a', 'b']] }],
            onbeforepaste: () => '1\t2\n3\t4\n\t6\n7\t8',
        });
        worksheet.updateSelectionFromCoords(0, 0, 1, 0);
        worksheet.paste(0, 0, 'x');
        expect(worksheet.getData()).to.eql([
            ['1', '2'],
            ['3', '4'],
            ['', '6'],
            ['7', '8'],
        ]);
        expect(worksheet.history.records.length).to.equal(2);
    });

    it('have a value for each cell when the handler changes the number of values', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: [['a', '', 'c', 'd']], mergeCells: { A1: [2, 1] } }],
            onbeforepaste: (instance, rows) => rows.map((row) => row.slice(1)),
        });
        worksheet.updateSelectionFromCoords(0, 0, 2, 0);
        worksheet.copy();
        worksheet.paste(0, 0, worksheet.clipboard.textarea.value);
        // The first value is the one of the covered cell
        expect(worksheet.getData()).to.eql([['a', '', 'c', 'd']]);
    });
});

describe('A copy of merged ranges', () => {
    const options = () => ({ data: [['a', '', 'c', 'd']], mergeCells: { A1: [2, 1] as [number, number] } });

    it('fits the same ranges of another worksheet', () => {
        const [first] = jspreadsheet(root, { worksheets: [options()] });
        const other = document.createElement('div');
        document.body.appendChild(other);
        const [second] = jspreadsheet(other, { worksheets: [{ ...options(), data: [['', '', '', 'z']] }] });
        first.updateSelectionFromCoords(0, 0, 2, 0);
        first.copy();
        second.paste(0, 0, first.clipboard.textarea.value);
        expect(second.getData()).to.eql([['a', '', 'c', 'z']]);
        jspreadsheet.destroy(other as Jspreadsheet.JspreadsheetInstanceElement);
        other.remove();
    });

    it('fits its ranges when an oncopy handler returns the same text', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [options()], oncopy: (instance, range, text) => text });
        worksheet.updateSelectionFromCoords(0, 0, 2, 0);
        worksheet.copy();
        worksheet.paste(0, 0, worksheet.clipboard.textarea.value);
        expect(worksheet.getData()).to.eql([['a', '', 'c', 'd']]);
    });

    it('goes back to its cells when the user selects from the last cell to the first one', () => {
        for (const [selection, mergeCells] of [
            [[2, 0, 0, 0], { A1: [2, 1] }],
            [[2, 2, 1, 1], { A1: [1, 2] }],
            [[0, 1, 1, 1], { B1: [1, 2] }],
        ] as [[number, number, number, number], Record<string, [number, number]>][]) {
            const data = ['1', '2', '3'].map((y) => ['a', 'b', 'c'].map((x) => x + y));
            const [worksheet] = jspreadsheet(root, { worksheets: [{ data, mergeCells }] });
            const before = worksheet.getData();
            worksheet.updateSelectionFromCoords(...selection);
            worksheet.copy();
            const event = new window.Event('paste', { bubbles: true, cancelable: true });
            Object.assign(event, { clipboardData: { getData: () => worksheet.clipboard.textarea.value } });
            worksheet.table.dispatchEvent(event);
            expect(worksheet.getData()).to.eql(before);
            expect(worksheet.history.records.length).to.be.greaterThan(0);
            root.innerHTML = '';
        }
    });

    it('goes back to its cells when oncopy makes the text from the selected range', async () => {
        const names = () => ['1', '2', '3', '4'].map((y) => ['a', 'b', 'c', 'd'].map((x) => x + y));
        for (const inSource of [true, false]) {
            for (const [selection, mergeCells, hidden, selected] of [
                // A range of rows, which the selection grows over
                [[0, 0, 2, 0], { C1: [1, 2] }, null, [0, 0, 2, 1]],
                // A range of columns whose covered cell has a value
                [[0, 0, 1, 0], { B1: [2, 1] }, null, [0, 0, 2, 0]],
                [[2, 1, 0, 0], { A1: [2, 1], B2: [1, 2] }, null, [0, 0, 2, 2]],
                // One merged range gives its first cell
                [[1, 1, 1, 1], { B2: [2, 2] }, null, [1, 1, 1, 1]],
                [[1, 1, 2, 2], { B2: [2, 2] }, null, [1, 1, 1, 1]],
                [[1, 0, 1, 0], { A1: [2, 2] }, 0, [0, 0, 0, 0]],
                // The hidden column is not in the area
                [[0, 0, 1, 1], { B1: [2, 1] }, 0, [1, 0, 2, 1]],
            ] as [[number, number, number, number], Record<string, [number, number]>, number | null, number[]][]) {
                const data = names();
                const columns = data[0].map((_, x): Jspreadsheet.Column => (x === hidden ? { type: 'hidden' } : {}));
                let copied: number[] = [];
                const [worksheet] = jspreadsheet(root, {
                    worksheets: [{ columns, mergeCells, ...(inSource ? { tableOverflow: true, rowSource: { count: 4, row: (y) => data[y] } } : { data }) }],
                    onchange: (instance, cell, x, y, value) => {
                        data[Number(y)][Number(x)] = value as string;
                    },
                    oncopy: (instance, [x1, y1, x2, y2]) => {
                        copied = [x1, y1, x2, y2];
                        const rows = inSource ? data : (instance.getData() as string[][]);
                        return rows
                            .slice(y1, y2 + 1)
                            .map((row) => row.slice(x1, x2 + 1).join('\t'))
                            .join('\n');
                    },
                });
                await new Promise((resolve) => setTimeout(resolve));
                const before = inSource ? names() : worksheet.getData();
                worksheet.updateSelectionFromCoords(...selection);
                worksheet.copy();
                expect(copied).to.eql(selected);
                const event = new window.Event('paste', { bubbles: true, cancelable: true });
                Object.assign(event, { clipboardData: { getData: () => worksheet.clipboard.textarea.value } });
                worksheet.table.dispatchEvent(event);
                expect(inSource ? data : worksheet.getData(), JSON.stringify([inSource, selection, mergeCells])).to.eql(before);
                root.innerHTML = '';
            }
        }
    });

    it('writes each other value of a text in the covered cells of a range that starts before the paste', () => {
        const names = () => ['1', '2', '3'].map((y) => ['a', 'b', 'c', 'd'].map((x) => x + y));
        const [first] = jspreadsheet(root, { worksheets: [{ data: names(), mergeCells: { B1: [2, 2] } }] });
        first.paste(0, 1, '1\t2\t3\t4');
        expect(first.getData()[1]).to.eql(['1', '2', '3', '4']);
        root.innerHTML = '';
        const [second] = jspreadsheet(root, { worksheets: [{ data: names(), mergeCells: { B1: [1, 3] } }] });
        second.paste(1, 1, '1\n2');
        expect(second.getData().map((row) => row[1])).to.eql(['b1', '1', '2']);
    });

    it('goes to the cell that an insert moved when onbeforeselection cancels the new selection', () => {
        let cancel = false;
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['a', 'b', 'c', 'd']] }], onbeforeselection: () => (cancel ? false : undefined) });
        worksheet.updateSelectionFromCoords(2, 0, 2, 0);
        cancel = true;
        worksheet.insertColumn(1, 0, true);
        const event = new window.Event('paste', { bubbles: true, cancelable: true });
        Object.assign(event, { clipboardData: { getData: () => 'x' } });
        worksheet.table.dispatchEvent(event);
        expect(worksheet.getData()).to.eql([['', 'a', 'b', 'x', 'd']]);
    });
});

describe('paste before the first cell', () => {
    it('changes nothing', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['a']] }] });
        expect(worksheet.paste(-1, 0, 'x')).to.equal(false);
        expect(worksheet.paste(0, -1, 'x')).to.equal(false);
        expect(worksheet.getData()).to.eql([['a']]);
    });
});
