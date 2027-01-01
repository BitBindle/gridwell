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
        const to = jspreadsheet(document.body.appendChild(document.createElement('div')), {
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
        jspreadsheet.destroy(to.element.closest('div.jss_container')!.parentElement as Jspreadsheet.JspreadsheetInstanceElement);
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

    for (const [name, columns] of [
        ['a square of a color', [{ type: 'color', render: 'square' }, {}, {}]],
        ['a square of a color over a hidden column', [{ type: 'hidden' }, { type: 'color', render: 'square' }, {}]],
        ['a checkbox', [{ type: 'checkbox' }, {}, {}]],
    ] as [string, Jspreadsheet.Column[]][]) {
        it(`copies no HTML for a merged range that shows ${name}`, () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: [['true', '', '']], columns, mergeCells: { A1: [2, 1] } }] })[0];
            worksheet.updateSelectionFromCoords(0, 0, 0, 0);
            worksheet.copy();
            expect(worksheet.clipboard.textarea.value).to.equal('true\ttrue');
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
