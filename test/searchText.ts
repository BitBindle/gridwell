import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet } from './support/jspreadsheet';

describe('The texts that a search finds (issue #384)', () => {
    it('are the values and the texts of the cells, and not their HTML', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['x', true, false, '1'],
                        ['y', false, true, '2'],
                    ],
                    columns: [
                        {
                            render(cell, value) {
                                cell.innerHTML = '<span class="foo"></span>';
                                cell.children[0].textContent = `${value as string} & co`;
                            },
                        },
                        { type: 'checkbox' },
                        { type: 'radio' },
                        {
                            type: 'dropdown',
                            source: [
                                { id: '1', name: 'Red' },
                                { id: '2', name: 'Blue' },
                            ],
                        },
                    ],
                    search: true,
                },
            ],
        })[0];
        for (const [query, results] of [
            ['input', []],
            ['checkbox', []],
            ['span', []],
            ['foo', []],
            ['amp;', []],
            ['y & co', [1]],
            ['red', [0]],
            ['BLUE', [1]],
            ['true', [0, 1]],
            ['x', [0]],
        ] as [string, number[]][]) {
            worksheet.search(query);
            expect(worksheet.view.results, query).to.eql(results);
        }
    });

    it('are the texts for a filter too', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [['1'], ['2']],
                    columns: [
                        {
                            type: 'dropdown',
                            source: [
                                { id: '1', name: 'R & D' },
                                { id: '2', name: 'Blue' },
                            ],
                        },
                    ],
                    filters: true,
                },
            ],
        })[0];
        worksheet.view.filters[0] = ['R & D'];
        worksheet.view.closeFilter(0);
        expect(worksheet.view.results).to.eql([0]);
    });
});

describe('The choice "(Blanks)" of a filter', () => {
    it('finds only the cells that show nothing', () => {
        const image = 'data:image/png;base64,AAAA';
        function icon(cell: HTMLElement, value: unknown) {
            cell.replaceChildren(...(value ? [document.createElement('i')] : []));
        }
        for (const [column, data, results] of [
            [{ type: 'image' }, [image, '', image], [1]],
            [{ render: icon }, ['a', '', 'b'], [1]],
            [{}, ['a', null, '=""'], [1, 2]],
            // An empty text node
            [{ render: (cell, value) => void cell.replaceChildren(value ? `${value as number} kg` : '') }, [0, 5, 0], [0, 2]],
        ] as [Jspreadsheet.Column, Jspreadsheet.CellValue[], number[]][]) {
            for (const opens of [false, true]) {
                const worksheet = jspreadsheet(root, { worksheets: [{ data: data.map((value) => [value]), columns: [column], filters: true }] })[0];
                if (opens) {
                    worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
                }
                worksheet.view.filters[0] = [''];
                worksheet.view.closeFilter(0);
                expect(worksheet.view.results).to.eql(results);
                jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
            }
        }
    });
});

describe('A search or a filter that saves the open editor (issue #385)', () => {
    /** Load three rows, and type a text in the editor of a row. */
    function load(row: number, text: string, options: Partial<Jspreadsheet.WorksheetOptions> = {}) {
        const results: unknown[] = [];
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['x'], ['y'], ['z'], ['=A2']], search: true, ...options }],
            onupdateresult: (_, found) => void results.push(found),
        })[0];
        worksheet.openEditor(worksheet.getCellFromCoords(0, row));
        (worksheet.editor.cell!.children[0] as HTMLInputElement).value = text;
        return { worksheet, results };
    }

    it('finds the saved value', () => {
        const { worksheet, results } = load(0, 'new');
        worksheet.search('new');
        expect(worksheet.getValue('A1')).to.equal('new');
        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(results).to.eql([[0]]);
        expect(worksheet.tbody.children.length).to.equal(1);
        expect(worksheet.rows[0].element.style.display).to.equal('');
    });

    it('finds the formula that names the saved cell', () => {
        const { worksheet } = load(1, 'new');
        worksheet.search('new');
        expect(worksheet.view.results).to.eql([1, 3]);
    });

    it('filters by the saved value', () => {
        const { worksheet, results } = load(2, 'x', { filters: true });
        worksheet.view.filters[0] = ['x'];
        worksheet.view.closeFilter(0);
        expect(worksheet.getValue('A3')).to.equal('x');
        expect(results).to.eql([[0, 2]]);
    });

    it('keeps the search of a handler', () => {
        const { worksheet } = load(0, 'new');
        worksheet.parent.config.onchange = (instance) => {
            worksheet.parent.config.onchange = undefined;
            instance.search('y');
        };
        worksheet.search('new');
        expect(worksheet.view.results).to.eql([1, 3]);
    });
});
