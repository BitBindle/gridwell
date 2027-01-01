import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

describe('Cells', () => {
    const create = () =>
        jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['US', 'Apples'],
                        ['UK', 'Carrots'],
                    ],
                },
            ],
        })[0];

    it('Get a cell by name or by coordinates', () => {
        const worksheet = create();

        const cell = worksheet.getCell('B2');

        expect(cell.tagName).to.equal('TD');
        expect(cell.getAttribute('data-x')).to.equal('1');
        expect(cell.getAttribute('data-y')).to.equal('1');
        expect(worksheet.getCell(1, 1)).to.equal(cell);
        expect(worksheet.getCellFromCoords(1, 1)).to.equal(cell);
    });

    it('Get the label of a cell', () => {
        const worksheet = create();

        expect(worksheet.getLabel('B2')).to.equal('Carrots');
        expect(worksheet.getLabel(0, 1)).to.equal('UK');
    });

    it('Make a cell read-only by name or by element', () => {
        const worksheet = create();

        worksheet.setReadOnly('A2', true);
        expect(worksheet.isReadOnly('A2')).to.equal(true);
        expect(worksheet.isReadOnly(0, 1)).to.equal(true);
        expect(worksheet.getCell('A2').classList.contains('readonly')).to.equal(true);

        worksheet.setReadOnly(worksheet.getCell('A2'), false);
        expect(worksheet.isReadOnly(0, 1)).to.equal(false);

        worksheet.setReadOnly(worksheet.getCell('B1'), true);
        expect(worksheet.isReadOnly('B1')).to.equal(true);
    });
});

describe('Render the cells', () => {
    it('hides the overflow of the cell on the left when textOverflow is on', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [['A long text that overflows', 'B', '']],
                    textOverflow: true,
                },
            ],
        })[0];

        expect(worksheet.getCell('A1').style.overflow).to.equal('hidden');
        expect(worksheet.getCell('B1').style.overflow).to.equal('');
        expect(worksheet.getCell('C1').style.overflow).to.equal('hidden');
    });

    it('calculates the formula in capitals outside the quotes when secureFormulas is on', () => {
        for (const [secureFormulas, expected] of [
            [false, '=sum(A1)&"cd"'],
            [true, '=SUM(A1)&"cd"'],
        ] as const) {
            const texts: string[] = [];
            const [worksheet] = jspreadsheet(root, {
                worksheets: [{ data: [['1', '=sum(a1)&"cd"']], secureFormulas }],
                formulaEngine: (instance, text) => {
                    texts.push(text);
                    return 'x';
                },
            });
            expect(texts).to.eql([expected]);
            // The data keeps the name of the function as it was written
            expect(worksheet.getValue('B1')).to.equal('=sum(A1)&"cd"');
            root.innerHTML = '';
        }
    });

    it('marks a negative number red when the mask asks for it', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [[-5], [5]],
                    columns: [{ mask: '0;[Red]0' }],
                },
            ],
        })[0];

        expect(worksheet.getCell('A1').classList.contains('red')).to.equal(true);
        expect(worksheet.getCell('A2').classList.contains('red')).to.equal(false);

        worksheet.setValue('A1', 3);

        expect(worksheet.getCell('A1').classList.contains('red')).to.equal(false);
    });

    it('removes the scripts from the HTML of a cell when parseHTML is on', () => {
        const worksheet = jspreadsheet(root, {
            parseHTML: true,
            worksheets: [
                {
                    data: [['<b>Bold</b><script>window.x = 1</script>']],
                },
            ],
        })[0];

        expect(worksheet.getCell('A1').innerHTML).to.equal('<b>Bold</b>');

        worksheet.setValue('A1', '<i>Italic</i><script>window.x = 1</script>');

        expect(worksheet.getCell('A1').innerHTML).to.equal('<i>Italic</i>');
    });

    it('gives a hidden cell its HTML from the start when parseHTML is on (issue #341)', () => {
        for (const parseHTML of [true, false]) {
            const [worksheet] = jspreadsheet(root, {
                parseHTML,
                worksheets: [{ data: [['<b>Bold</b><script>window.x = 1</script>', 'b']], columns: [{ type: 'hidden' }, {}] }],
            });
            const label = worksheet.getLabel('A1');
            expect(label).to.equal(parseHTML ? '<b>Bold</b>' : '&lt;b&gt;Bold&lt;/b&gt;&lt;script&gt;window.x = 1&lt;/script&gt;');
            worksheet.setValue('A1', worksheet.getValue('A1')!);
            expect(worksheet.getLabel('A1')).to.equal(label);
            root.innerHTML = '';
        }
    });

    it('reads the HTML of a cell only once in the page when parseHTML is on, so that its images load once', () => {
        const html = '<img alt="once">';
        const { set, get } = Object.getOwnPropertyDescriptor(window.Element.prototype, 'innerHTML')!;
        const elements: string[] = [];
        Object.defineProperty(window.Element.prototype, 'innerHTML', {
            configurable: true,
            get,
            set(this: Element, value: string) {
                // The content of a template is in no page
                if (value === html && this.localName !== 'template') {
                    elements.push(this.localName);
                }
                set!.call(this, value);
            },
        });
        try {
            jspreadsheet(root, { parseHTML: true, worksheets: [{ data: [[html]] }] });
        } finally {
            Object.defineProperty(window.Element.prototype, 'innerHTML', { configurable: true, get, set });
        }
        expect(elements).to.eql(['td']);
    });

    it('shows nothing for undefined when parseHTML is on', () => {
        for (const type of ['hidden', 'text'] as const) {
            const [worksheet] = jspreadsheet(root, {
                parseHTML: true,
                worksheets: [{ data: [['a', 'b']], columns: [{ type }, {}] }],
            });
            worksheet.setValue('A1', undefined);
            expect(worksheet.getLabel('A1')).to.equal('');
            root.innerHTML = '';
        }
    });

    it('removes the scripts from the HTML of a custom column when parseHTML is on', () => {
        const [worksheet] = jspreadsheet(root, {
            parseHTML: true,
            worksheets: [{ data: [['<b>Bold</b><script>window.x = 1</script>']], columns: [{ type: {} }] }],
        });
        expect(worksheet.getCell('A1')!.innerHTML).to.equal('<b>Bold</b>');
    });

    it('shows the text of the items of a dropdown column', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [['1;2'], ['3']],
                    columns: [
                        {
                            type: 'dropdown',
                            multiple: true,
                            source: [
                                { id: '1', name: 'One' },
                                { id: '2', name: 'Two' },
                                { id: '3', name: 'Three' },
                            ],
                        },
                    ],
                },
            ],
        })[0];

        expect(worksheet.getCell('A1').textContent).to.equal('One; Two');
        expect(worksheet.getCell('A2').textContent).to.equal('Three');

        worksheet.setValue('A2', '2');

        expect(worksheet.getCell('A2').textContent).to.equal('Two');
    });

    it('sets the value of a radio cell when it is clicked', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [[false], [true]],
                    columns: [{ type: 'radio' }],
                },
            ],
        })[0];

        const input = worksheet.getCell('A1').querySelector('input')!;
        expect(input.type).to.equal('radio');

        input.click();

        expect(worksheet.getValue('A1')).to.equal(true);
    });

    it('keeps the radios of other worksheets and columns', () => {
        const column = { type: 'radio' } as const;
        const options = () => ({
            worksheets: [
                {
                    data: [
                        [true, true],
                        [false, false],
                    ],
                    columns: [column, column],
                },
            ],
        });
        const other = document.body.appendChild(document.createElement('div'));
        const both = [root, other].map((element) => jspreadsheet(element, options())[0]);
        const checked = () =>
            both.map((worksheet) => [...worksheet.tbody.querySelectorAll<HTMLInputElement>('input')].map((input) => (input.checked ? 1 : 0)).join(''));
        expect(checked()).to.eql(['1100', '1100']);
        both[0].records[1][0].element.querySelector('input')!.click();
        expect(checked()).to.eql(['0110', '1100']);

        // The name moves with the column, also for the cells of a new row
        both[0].moveColumn(0, 1);
        both[0].insertRow(1, 1, false);
        both[0].insertColumn(1, 0, true, [{ type: 'radio' }]);
        const groups = [0, 1, 2].map((x) => new Set(both[0].records.map((row) => row[x].element.querySelector('input')!.name)));
        expect(groups.map((group) => group.size)).to.eql([1, 1, 1]);
        expect(new Set(groups.flatMap((group) => [...group])).size).to.equal(3);
        jspreadsheet.destroy(other as unknown as Jspreadsheet.JspreadsheetInstanceElement);
        other.remove();
    });

    for (const type of ['checkbox', 'radio'] as const) {
        describe(`a click on a ${type}`, () => {
            function load(handlers: Partial<Jspreadsheet.SpreadsheetOptions>) {
                const worksheet = jspreadsheet(root, { worksheets: [{ data: [[true], [false], [false]], columns: [{ type }] }], ...handlers })[0];
                const inputs = [...worksheet.tbody.querySelectorAll('input')];
                return { worksheet, inputs, checked: () => inputs.map((input) => input.checked) };
            }

            it('shows the value again when onbeforechange cancels the change', () => {
                const { worksheet, inputs, checked } = load({ onbeforechange: () => false });
                inputs[1].click();
                expect(worksheet.getColumnData(0)).to.eql([true, false, false]);
                expect(checked()).to.eql([true, false, false]);
            });

            it('shows the value again in a read-only cell', () => {
                const { worksheet, inputs, checked } = load({});
                worksheet.setReadOnly('A2', true);
                inputs[1].click();
                expect(checked()).to.eql([true, false, false]);
            });

            it('shows the values that a handler sets instead', () => {
                let cancel = true;
                const { worksheet, inputs, checked } = load({
                    onbeforechange: (instance) => {
                        if (cancel) {
                            cancel = false;
                            instance.setValue('A3', true);
                            return false;
                        }
                    },
                });
                inputs[1].click();
                expect(checked()).to.eql(worksheet.getColumnData(0));
                expect(checked()).to.eql([type === 'checkbox', false, true]);
            });

            it('shows the value again when a handler throws, also with a name of the application', () => {
                const { worksheet, inputs, checked } = load({
                    onbeforechange: () => {
                        throw new Error('handler');
                    },
                });
                for (const input of inputs) {
                    input.name = 'application';
                }
                const errors: string[] = [];
                const listener = (event: ErrorEvent) => {
                    errors.push(event.message);
                    event.preventDefault();
                };
                window.addEventListener('error', listener);
                inputs[1].click();
                window.removeEventListener('error', listener);
                expect(errors.length).to.equal(1);
                expect(errors[0]).to.contain('handler');
                expect(checked()).to.eql([true, false, false]);
                expect(worksheet.getColumnData(0)).to.eql([true, false, false]);
            });

            it('shows the values when a handler gives a value that does not check', () => {
                const { inputs, checked } = load({ onbeforechange: () => 0 });
                inputs[1].click();
                expect(checked()).to.eql([true, false, false]);
            });

            it('shows the values when a handler deletes the row', () => {
                const { worksheet, inputs, checked } = load({
                    onbeforechange: (instance) => {
                        instance.deleteRow(1);
                        return false;
                    },
                });
                inputs[1].click();
                expect(worksheet.getColumnData(0)).to.eql([true, false]);
                expect([checked()[0], checked()[2]]).to.eql([true, false]);
            });
        });
    }

    it('clears an image cell with null', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['data:image/gif;base64,R0lGODlhAQABAAAAACw=']], columns: [{ type: 'image' }] }] })[0];
        // @ts-expect-error -- null is not a value in the typings, but an application can have it
        worksheet.setValue('A1', null);
        expect(worksheet.getValue('A1')).to.equal('');
        expect(worksheet.getCell('A1').innerHTML).to.equal('');

        // Also while its editor is open
        worksheet.openEditor(worksheet.getCell('A1') as HTMLTableCellElement);
        // @ts-expect-error -- as above
        worksheet.setValue('A1', null);
        expect(worksheet.getValue('A1')).to.equal('');
    });

    it('shows a square of the color for a color column with the render square', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [['#ff0000']],
                    columns: [{ type: 'color', render: 'square' }],
                },
            ],
        })[0];

        const square = worksheet.getCell('A1').querySelector<HTMLElement>('div.color')!;
        expect(square.style.backgroundColor).to.equal('rgb(255, 0, 0)');

        worksheet.setValue('A1', '#00ff00');

        expect(worksheet.getCell('A1').querySelector<HTMLElement>('div.color')!.style.backgroundColor).to.equal('rgb(0, 255, 0)');
    });
});

describe('Update the table after the cells change', () => {
    it('adds the spare rows and columns that minSpareRows and minSpareCols ask for', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['A', 'B'],
                        ['C', 'D'],
                    ],
                    minSpareRows: 1,
                    minSpareCols: 1,
                },
            ],
        })[0];

        expect(worksheet.rows.length).to.equal(3);
        expect(worksheet.headers.length).to.equal(3);

        worksheet.setValue('C3', 'E');

        expect(worksheet.rows.length).to.equal(4);
        expect(worksheet.headers.length).to.equal(4);
    });
});

describe('Checkbox and radio cells', () => {
    const checked = (worksheet: Worksheet) => worksheet.records.map((row) => (row[0].element.children[0] as HTMLInputElement).checked);
    const results = (worksheet: Worksheet) => worksheet.records.map((row) => row[1].element.textContent);
    const values = (worksheet: Worksheet) => worksheet.getColumnData(0);

    function load(
        type: 'checkbox' | 'radio',
        options: Partial<Jspreadsheet.WorksheetOptions> = {},
        spreadsheet: Partial<Jspreadsheet.SpreadsheetOptions> = {}
    ) {
        return jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        [true, '=A1'],
                        [false, '=A2'],
                        [false, '=A3'],
                    ],
                    columns: [{ type }, {}],
                    ...options,
                },
            ],
            ...spreadsheet,
        })[0];
    }

    it('checks the old radio again in the undo', () => {
        const worksheet = load('radio');
        worksheet.setValue('A2', true);
        expect([values(worksheet), checked(worksheet), results(worksheet)]).to.eql([
            [false, true, false],
            [false, true, false],
            ['0', '1', '0'],
        ]);
        worksheet.undo();
        expect([values(worksheet), checked(worksheet), results(worksheet)]).to.eql([
            [true, false, false],
            [true, false, false],
            ['1', '0', '0'],
        ]);
        worksheet.redo();
        expect([values(worksheet), checked(worksheet), results(worksheet)]).to.eql([
            [false, true, false],
            [false, true, false],
            ['0', '1', '0'],
        ]);
    });

    it('gives the radio that another one unchecks to onafterchanges', () => {
        const changes: unknown[] = [];
        const worksheet = load(
            'radio',
            {},
            { onafterchanges: (instance, records) => changes.push(...records.map(({ x, y, value, oldValue }) => [x, y, value, oldValue])) }
        );
        worksheet.setValueFromCoords(0, 1, true);
        expect(changes.slice(0, 2)).to.eql([
            [0, 0, false, true],
            [0, 1, true, false],
        ]);
    });

    it('checks a cell for the text "TRUE", as setValue does', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['TRUE'], ['']], columns: [{ type: 'checkbox' }] }] })[0];
        worksheet.setValue('A2', 'TRUE');
        expect(checked(worksheet)).to.eql([true, true]);
    });

    it('keeps the text of the cell next to a radio off the radio that another one unchecks', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['a', true],
                        ['b', false],
                    ],
                    columns: [{}, { type: 'radio' }],
                    textOverflow: true,
                },
            ],
        });
        const overflow = () => ['A1', 'A2'].map((name) => worksheet.getCell(name)!.style.overflow);
        expect(overflow()).to.eql(['hidden', 'hidden']);
        worksheet.setValue('B2', true);
        expect(overflow()).to.eql(['hidden', 'hidden']);
        worksheet.undo();
        expect(overflow()).to.eql(['hidden', 'hidden']);
    });

    it('checks a radio when the render function of the one that it unchecks throws an error', () => {
        let fails = false;
        const [worksheet] = jspreadsheet(root, {
            worksheets: [
                {
                    data: [[false], [true], [false]],
                    columns: [
                        {
                            type: 'radio',
                            render: (cell, value, x, y) => {
                                if (fails && Number(y) === 1) {
                                    throw new Error('render');
                                }
                            },
                        },
                    ],
                },
            ],
        });
        fails = true;
        expect(() => worksheet.setValue('A1', true)).to.throw('render');
        expect(worksheet.getData()).to.eql([[true], [false], [false]]);
        expect([...worksheet.tbody.querySelectorAll('input')].map((input) => input.checked)).to.eql([true, false, false]);
    });

    it('unchecks a radio on another page', () => {
        const worksheet = load('radio', { pagination: 2 });
        worksheet.setValue('A3', true);
        expect([values(worksheet), checked(worksheet)]).to.eql([
            [false, false, true],
            [false, false, true],
        ]);
    });

    it('keeps the checked radio when another one gets the value false', () => {
        const worksheet = load('radio');
        worksheet.setValue('A2', false);
        expect([values(worksheet), checked(worksheet)]).to.eql([
            [true, false, false],
            [true, false, false],
        ]);
    });

    it('keeps the checked radio when onbeforechange cancels the change', () => {
        const worksheet = load('radio', {}, { onbeforechange: () => false });
        worksheet.setValue('A2', true);
        expect(values(worksheet)).to.eql([true, false, false]);
        expect(worksheet.history.canUndo()).to.equal(false);
    });

    for (const type of ['checkbox', 'radio'] as const) {
        it(`calculates the formulas when the space key changes a ${type}`, () => {
            const worksheet = load(type);
            worksheet.updateSelectionFromCoords(0, 1, 0, 1);
            worksheet.editor.setCheckRadioValue();
            expect(results(worksheet)).to.eql([type === 'radio' ? '0' : '1', '1', '0']);
            worksheet.undo();
            expect(results(worksheet)).to.eql(['1', '0', '0']);
        });
    }
});

describe('The undo of a change of a read-only cell', () => {
    it('gives the old value back, and the redo the new value', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a', 'b']], columns: [{ readOnly: true }, {}] }] })[0];
        worksheet.setValue(['A1', 'B1'], 'x', true);
        worksheet.undo();
        expect(worksheet.getData()).to.eql([['a', 'b']]);
        worksheet.redo();
        expect(worksheet.getData()).to.eql([['x', 'x']]);
    });

    it('keeps a cell that the application made read-only after the change', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a', 'b']] }] })[0];
        worksheet.setValue(['A1', 'B1'], 'x');
        worksheet.setReadOnly('A1', true);
        worksheet.undo();
        expect(worksheet.getData()).to.eql([['x', 'b']]);
        worksheet.setReadOnly('A1', false);
        worksheet.setValue('A1', 'a');
        worksheet.undo();
        worksheet.setReadOnly('A1', true);
        worksheet.redo();
        expect(worksheet.getData()).to.eql([['x', 'b']]);
    });

    for (const [name, cell, undone] of [
        ['the old radio', 'A1', [true, false]],
        ['the new radio', 'A2', [false, true]],
    ] as const) {
        it(`keeps one radio checked when ${name} is read-only`, () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: [[true], [false]], columns: [{ type: 'radio' }] }] })[0];
            if (name === 'the old radio') {
                worksheet.setReadOnly(cell, true);
            }
            worksheet.setValue('A2', true);
            worksheet.setReadOnly(cell, true);
            worksheet.undo();
            expect(worksheet.getColumnData(0)).to.eql(undone);
            worksheet.redo();
            expect(worksheet.getColumnData(0)).to.eql([false, true]);
        });
    }
});

describe('One checked radio in each radio column (issue #331)', () => {
    const columns: Jspreadsheet.Column[] = [{ type: 'radio' }, {}];
    const inputs = (worksheet: Worksheet) => worksheet.records.map((row) => (row[0].element.children[0] as HTMLInputElement).checked);
    const create = (options: Jspreadsheet.WorksheetOptions) => jspreadsheet(root, { worksheets: [{ columns, ...options }] })[0];
    const values = (worksheet: Worksheet) => worksheet.getColumnData(0);

    for (const options of [{}, { pagination: 1 }, { lazyLoading: true, tableOverflow: true }]) {
        it(`keeps the last one of the data, with ${Object.keys(options)[0] ?? 'all rows'}`, () => {
            const worksheet = create({ data: [[true], ['true'], [false]], ...options });
            expect(values(worksheet)).to.eql([false, true, false]);
            expect(inputs(worksheet)).to.eql([false, true, false]);

            worksheet.setData([[1], [0], ['1']]);
            expect(values(worksheet)).to.eql([false, false, true]);
            expect(inputs(worksheet)).to.eql([false, false, true]);
        });
    }

    it('keeps the one of a new row, and checks the old one in the undo', () => {
        const worksheet = create({
            data: [
                [false, ''],
                [false, ''],
                [true, ''],
            ],
        });
        worksheet.insertRow([true], 0, true);
        for (const _ of [1, 2]) {
            expect(values(worksheet)).to.eql([true, false, false, false]);
            expect(inputs(worksheet)).to.eql([true, false, false, false]);
            worksheet.undo();
            expect(values(worksheet)).to.eql([false, false, true]);
            expect(inputs(worksheet)).to.eql([false, false, true]);
            worksheet.redo();
        }
    });

    it('keeps the last one when a merged range over it is refused', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: [[true], [false], [true]], columns: [{ type: 'radio' }], mergeCells: { A2: [1, 5] } }],
        });
        expect(worksheet.getMerge()).to.eql({});
        expect(worksheet.getData()).to.eql([[false], [false], [true]]);
    });

    it('checks the old one again in the undo of an insert whose render function threw an error', () => {
        let armed = false;
        const render = (td: HTMLTableCellElement, value: unknown, x: number | string, y: number | string) => {
            if (armed && Number(y) === 0 && value === false) {
                armed = false;
                throw new Error('render');
            }
        };
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [[true], [false]], columns: [{ type: 'radio', render }] }] });
        armed = true;
        expect(() => worksheet.insertRow([true], 1, false)).to.throw('render');
        worksheet.undo();
        expect(worksheet.getData()).to.eql([[true], [false]]);
    });

    it('gives the data of all columns back in an undo whose render function throws an error', () => {
        let armed = false;
        const render = () => {
            if (armed) {
                armed = false;
                throw new Error('render');
            }
        };
        const [worksheet] = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        [true, true],
                        [false, false],
                    ],
                    columns: [{ type: 'radio', render }, { type: 'radio' }],
                },
            ],
        });
        worksheet.insertRow([true, true], 1, false);
        armed = true;
        expect(() => worksheet.undo()).to.throw('render');
        expect(worksheet.getData()).to.eql([
            [true, true],
            [false, false],
        ]);
    });

    it('keeps the one of a merged range when a cell that the range covers is checked too', () => {
        const worksheet = create({ data: [[true], [true], [false]], mergeCells: { A1: [1, 2] } });
        expect(values(worksheet)).to.eql([true, false, false]);
        expect(inputs(worksheet)).to.eql([true, true, false]);
        worksheet.setData([[true], [true], [false]]);
        expect(values(worksheet)).to.eql([true, false, false]);
        expect(inputs(worksheet)).to.eql([true, true, false]);
    });

    it('works with cells that show a text in place of the input', () => {
        const show = (td: HTMLTableCellElement, value: unknown) => {
            td.textContent = value === true ? 'yes' : 'no';
        };
        let inserts = 0;
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: [[true], [false]], columns: [{ type: 'radio', render: show }] }],
            oninsertrow: () => inserts++,
        });
        const texts = () => worksheet.records.map((row) => row[0].element.textContent);
        worksheet.insertRow([true]);
        expect([inserts, values(worksheet), texts()]).to.eql([1, [false, false, true], ['no', 'no', 'yes']]);
        worksheet.undo();
        expect([values(worksheet), texts()]).to.eql([
            [true, false],
            ['yes', 'no'],
        ]);
        worksheet.setValue('A2', true);
        expect([values(worksheet), texts()]).to.eql([
            [false, true],
            ['no', 'yes'],
        ]);
    });

    it('shows each change in an input that the application put in a label', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: [[true], [false]], columns: [{ type: 'radio' }] }],
            oncreatecell: (instance, td) => {
                const label = document.createElement('label');
                label.append(...td.childNodes, 'Paid');
                td.replaceChildren(label);
            },
        });
        const checked = () => worksheet.records.map((row) => row[0].element.querySelector('input')!.checked);
        worksheet.insertRow([true]);
        expect(checked()).to.eql([false, false, true]);
        worksheet.undo();
        expect(checked()).to.eql([true, false]);
        worksheet.setValue('A2', true);
        expect(checked()).to.eql([false, true]);
        worksheet.undo();
        expect(checked()).to.eql([true, false]);
    });

    it('toggles a checkbox that shows a text or is in another element with openEditor', () => {
        for (const render of [
            (td: HTMLTableCellElement, value: unknown) => void (td.textContent = String(value)),
            (td: HTMLTableCellElement) => {
                if (td.firstElementChild?.tagName === 'INPUT') {
                    const div = document.createElement('div');
                    div.append(...td.childNodes);
                    td.append(div);
                }
            },
        ]) {
            const worksheet = create({ data: [[false]], columns: [{ type: 'checkbox', render }] });
            for (const expected of [true, false, true]) {
                worksheet.openEditor(worksheet.getCell('A1') as HTMLTableCellElement);
                expect(worksheet.getValue('A1')).to.equal(expected);
            }
            root.innerHTML = '';
        }
    });

    it('calculates the formulas that name the old radio after an insert, an undo and a redo', () => {
        const worksheet = create({ data: [[false, '=A2+10'], [true]] });
        const result = () => worksheet.records.map((row) => row[1].element.textContent).join('');
        expect(result()).to.equal('11');
        worksheet.insertRow([true]);
        expect(result()).to.equal('10');
        worksheet.undo();
        expect(result()).to.equal('11');
        worksheet.redo();
        expect(result()).to.equal('10');
    });

    it('checks the old radio at its new place in the undo', () => {
        const worksheet = create({ data: [[true], [false], [false]] });
        worksheet.insertRow([true]);
        worksheet.moveRow(0, 2);
        worksheet.undo();
        worksheet.undo();
        expect(values(worksheet)).to.eql([true, false, false]);
    });

    it('keeps the last one when several rows are the same array', () => {
        const row = [true, 'a'];
        const worksheet = create({ data: [row, row, row] });
        expect(inputs(worksheet)).to.eql([false, false, true]);
    });

    it('keeps the last one of a new column', () => {
        const worksheet = create({ data: [[false], [false], [false]] });
        worksheet.insertColumn([true, true], 0, true, [{ type: 'radio' }]);
        for (const _ of [1, 2]) {
            expect(values(worksheet)).to.eql([false, true, false]);
            expect(inputs(worksheet)).to.eql([false, true, false]);
            worksheet.undo();
            worksheet.redo();
        }
    });

    it('keeps the one of the rows that come in the window of the row source mode', () => {
        const worksheet = create({ tableOverflow: true, rowSource: { count: 100, buffer: 10, row: (y) => [y === 0 || y === 25, ''] } });
        expect(worksheet.getValue('A1')).to.equal(true);
        worksheet.scrollToRow(5);
        worksheet.scrollToRow(20);
        const checked = Array.from(worksheet.tbody.querySelectorAll('input')).filter((input) => input.checked);
        expect(checked.map((input) => input.getAttribute('aria-label'))).to.eql(['A26']);
    });

    it('calculates with the booleans of the checkboxes in later cells', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['=B1+B2', 'true'],
                        ['', 'true'],
                    ],
                    columns: [{}, { type: 'checkbox' }],
                },
            ],
        });
        expect(worksheet.records[0][0].element.textContent).to.equal('2');
    });
});

describe('The accessible names of checkboxes and radios (issue #333)', () => {
    const labels = (worksheet: Worksheet) => Array.from(worksheet.tbody.querySelectorAll('input')).map((input) => input.getAttribute('aria-label'));

    for (const type of ['checkbox', 'radio'] as const) {
        it(`follow the cells of a ${type} column`, () => {
            const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [[false], [true], [false]], columns: [{ type }] }] });
            expect(labels(worksheet)).to.eql(['A1', 'A2', 'A3']);
            worksheet.insertRow(1, 0, true);
            expect(labels(worksheet)).to.eql(['A1', 'A2', 'A3', 'A4']);
            worksheet.insertColumn(1, 0, true);
            expect(labels(worksheet)).to.eql(['B1', 'B2', 'B3', 'B4']);
            worksheet.undo();
            worksheet.undo();
            expect(labels(worksheet)).to.eql(['A1', 'A2', 'A3']);
            worksheet.moveRow(0, 2);
            expect(labels(worksheet)).to.eql(['A1', 'A2', 'A3']);
            worksheet.orderBy(0, 1);
            expect(labels(worksheet)).to.eql(['A1', 'A2', 'A3']);
            worksheet.setMerge('A1', 1, 2);
            worksheet.insertRow(1, 0, true);
            worksheet.removeMerge('A2');
            expect(labels(worksheet)).to.eql(['A1', 'A2', 'A3', 'A4']);
        });
    }

    it('keep the name that the render function of the column gives', () => {
        const render = (td: HTMLTableCellElement) => td.children[0]?.setAttribute('aria-label', 'Paid');
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [[false]], columns: [{ type: 'checkbox', render }] }] });
        worksheet.insertRow(1, 0, true);
        expect(labels(worksheet)).to.eql(['Paid', 'Paid']);
    });

    it('come back when the application takes its name away', () => {
        const render = (td: HTMLTableCellElement) => {
            const input = td.querySelector('input')!;
            input.title = input.checked ? 'Paid' : '';
        };
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [[true]], columns: [{ type: 'checkbox', render }] }] });
        expect(labels(worksheet)).to.eql([null]);
        worksheet.insertRow(1, 0, true);
        expect(labels(worksheet)).to.eql(['A1', null]);
        worksheet.setValue('A2', false);
        expect(labels(worksheet)).to.eql(['A1', 'A2']);
        worksheet.setValue('A2', true);
        expect(labels(worksheet)).to.eql(['A1', null]);
    });

    for (const [name, own] of [
        ['a title', (td: HTMLTableCellElement) => (td.querySelector('input')!.title = 'Paid')],
        ['aria-labelledby', (td: HTMLTableCellElement) => td.querySelector('input')!.setAttribute('aria-labelledby', 'paid')],
        [
            'a label',
            (td: HTMLTableCellElement) => {
                const label = document.createElement('label');
                label.append(...td.childNodes, 'Paid');
                td.replaceChildren(label);
            },
        ],
    ] as const) {
        it(`do not hide ${name} of the application`, () => {
            for (const options of [{ oncreatecell: (instance: unknown, td: HTMLTableCellElement) => void own(td) }, { render: own }]) {
                const { oncreatecell, render } = options as { oncreatecell?: (instance: unknown, td: HTMLTableCellElement) => void; render?: typeof own };
                const [worksheet] = jspreadsheet(root, {
                    worksheets: [{ data: [[false], [true]], columns: [{ type: 'checkbox', render }] }],
                    ...(oncreatecell && { oncreatecell }),
                });
                expect(labels(worksheet)).to.eql([null, null]);
                worksheet.insertRow(1, 0, true);
                expect(labels(worksheet)).to.eql([null, null, null]);
                root.innerHTML = '';
            }
        });
    }

    it('stay when a label in the cell does not name the input', () => {
        for (const [html, expected] of [
            ['<label class="switch"><i></i><span class="slider"></span></label>', 'A1'],
            ['<i></i><label>Other</label>', 'A1'],
            ['<i></i><label>Note <input type="text"></label>', 'A1'],
            ['<label><i></i><img alt=""></label>', 'A1'],
            ['<label><i></i><span aria-hidden="true">check_box</span><b style="display: none">x</b><style>b {}</style></label>', 'A1'],
            ['<label><i></i><img alt="Paid"></label>', null],
            ['<label title="Paid"><i></i></label>', null],
            ['<label><i></i><b aria-labelledby="paid"></b></label>', null],
            ['<label><i></i><input type="text" value="Paid"></label>', null],
        ] as const) {
            const [worksheet] = jspreadsheet(root, {
                worksheets: [{ data: [[true]], columns: [{ type: 'checkbox' }] }],
                oncreatecell: (instance, td) => {
                    const input = td.querySelector('input')!;
                    td.innerHTML = html;
                    td.querySelector('i')!.replaceWith(input);
                },
            });
            expect(worksheet.getCell('A1')!.querySelector('input')!.getAttribute('aria-label')).to.equal(expected);
            root.innerHTML = '';
        }
    });

    it('give way to a label while the cell is not in the document, as in a browser', () => {
        // jsdom has the labels of an input in any tree
        const labels = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'labels')!;
        const control = Object.getOwnPropertyDescriptor(window.HTMLLabelElement.prototype, 'control')!;
        Object.defineProperty(window.HTMLInputElement.prototype, 'labels', {
            configurable: true,
            get(this: HTMLInputElement) {
                return this.isConnected ? labels.get!.call(this) : [];
            },
        });
        Object.defineProperty(window.HTMLLabelElement.prototype, 'control', {
            configurable: true,
            get(this: HTMLLabelElement) {
                return this.isConnected || !this.htmlFor ? control.get!.call(this) : null;
            },
        });
        try {
            for (const [html, expected] of [
                ['<label><i></i> Paid</label>', null],
                ['<i id="paid"></i><label for="paid">Paid</label>', null],
                ['<i id="paid"></i><label for="other">Other</label>', 'A1'],
            ] as const) {
                const [worksheet] = jspreadsheet(root, {
                    worksheets: [{ data: [[true]], columns: [{ type: 'checkbox' }] }],
                    oncreatecell: (instance, td) => {
                        const input = td.querySelector('input')!;
                        td.innerHTML = html;
                        const place = td.querySelector('i')!;
                        input.id = place.id;
                        place.replaceWith(input);
                    },
                });
                const input = worksheet.getCell('A1')!.querySelector('input')!;
                expect(input.getAttribute('aria-label')).to.equal(expected);
                worksheet.setValue('A1', false);
                expect(input.getAttribute('aria-label')).to.equal(expected);
                root.innerHTML = '';
            }
        } finally {
            Object.defineProperty(window.HTMLInputElement.prototype, 'labels', labels);
            Object.defineProperty(window.HTMLLabelElement.prototype, 'control', control);
        }
    });

    it('do not change the inputs of the application in the cells of other columns', () => {
        const html = '<label>Paid <input type="checkbox" aria-label="A1"></label>';
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [[html]], columns: [{ type: 'html' }] }] });
        expect(worksheet.getCell('A1')!.innerHTML).to.equal(html);
        expect(worksheet.getLabel('A1')).to.equal(html);
        worksheet.insertRow(1, 0, true);
        expect(worksheet.getCell('A2')!.innerHTML).to.equal(html);
    });

    it('give way to a label that the application makes with the HTML of the cell', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: [[false], [true]], columns: [{ type: 'checkbox' }] }],
            oncreatecell: (instance, td) => {
                td.innerHTML = `<label>${td.innerHTML} Paid</label>`;
            },
        });
        expect(labels(worksheet)).to.eql([null, null]);
        expect(worksheet.getLabel('A1')).not.to.include('aria-label');
        worksheet.insertRow(1, 0, true);
        expect(labels(worksheet)).to.eql([null, null, null]);
        worksheet.setValue('A2', true);
        expect(worksheet.getCell('A2')!.querySelector('input')!.checked).to.equal(true);
    });

    it('are not a part of the value that a search, a filter or getLabel reads', () => {
        const data = Array.from({ length: 12 }, (_, y) => [y % 2 === 0, `x${y % 3}`]);
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data, columns: [{ type: 'checkbox' }, {}], search: true, filters: true }] });
        for (const query of ['12', 'a1', 'label']) {
            worksheet.search(query);
            expect(worksheet.view.results).to.eql([]);
        }
        worksheet.search('');
        for (const html of [
            worksheet.getLabel('A2'),
            worksheet.getValue('A2', true),
            worksheet.getValueFromCoords(0, 1, true),
            worksheet.getRowData(1, true)![0],
            worksheet.getColumnData(0, true)[1],
            worksheet.getData(false, true)[1][0],
        ]) {
            expect(html).to.equal('<input type="checkbox" name="c0">');
        }
        expect(labels(worksheet)[1]).to.equal('A2');
        const cell = worksheet.getCell('A2') as HTMLTableCellElement;
        cell.prepend('aria-label="A2" ');
        expect(worksheet.getLabel('A2')).to.equal('aria-label="A2" <input type="checkbox" name="c0">');
    });
});
