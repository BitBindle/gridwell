import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

/** Type a text in the editor of a cell. */
function edit(worksheet: Worksheet, x: number, y: number, text: string) {
    const cell = worksheet.getCellFromCoords(x, y);
    worksheet.openEditor(cell);
    (cell.children[0] as HTMLInputElement).value = text;
    return cell;
}

describe('The search box when the search is over (issue #388)', () => {
    function load(options: Partial<Jspreadsheet.WorksheetOptions> = {}) {
        return jspreadsheet(root, {
            confirm: () => true,
            worksheets: [{ data: [['ab'], ['ac'], ['b']], columns: [{}], search: true, filters: true, ...options }],
        })[0];
    }

    it('is empty after a filter, also when the list is closed without a choice', () => {
        const worksheet = load();
        worksheet.search('b');
        worksheet.view.filters[0] = ['ac'];
        worksheet.view.closeFilter(0);
        expect(worksheet.view.results).to.eql([1]);
        expect(worksheet.searchInput.value).to.equal('');

        for (const picks of [true, false]) {
            worksheet.search('b');
            expect(worksheet.searchInput.value).to.equal('b');
            worksheet.openFilter(0);
            if (picks) {
                worksheet.filter!.querySelector<HTMLElement>('.jdropdown-item')!.click();
            }
            worksheet.filter!.querySelector<HTMLElement & { dropdown: { close(): void } }>('.jdropdown')!.dropdown.close();
            expect(worksheet.view.results).to.eql(picks ? [0] : null);
            expect(worksheet.searchInput.value).to.equal('');
        }
    });

    it('keeps its text and the caret during a search, also with the option filters', () => {
        for (const filters of [true, false]) {
            const worksheet = load({ filters });
            const box = worksheet.searchInput;
            box.value = 'ab';
            box.setSelectionRange(1, 1);
            worksheet.search('ab');
            expect(worksheet.view.results).to.eql([0]);
            expect([box.value, box.selectionStart]).to.eql(['ab', 1]);
        }
    });

    it('keeps the text that the user types while a sort applies the filter again', () => {
        const worksheet = load();
        worksheet.view.filters[0] = ['ac', 'b'];
        worksheet.view.closeFilter(0);
        worksheet.searchInput.value = 'ty';
        worksheet.orderBy(0, 1);
        expect(worksheet.view.results).to.eql([0, 1]);
        expect(worksheet.searchInput.value).to.equal('ty');
    });

    it('is empty after resetFilters', () => {
        const worksheet = load();
        worksheet.search('b');
        worksheet.resetFilters();
        expect(worksheet.view.results).to.equal(null);
        expect(worksheet.searchInput.value).to.equal('');
    });

    for (const [name, action] of [
        ['insertRow', (w) => w.insertRow(1, 0)],
        ['deleteRow', (w) => w.deleteRow(0, 1)],
        ['moveRow', (w) => w.moveRow(0, 1)],
    ] as [string, (worksheet: Worksheet) => void][]) {
        it(`is empty after ${name} with a search that finds all rows`, () => {
            const worksheet = load({ data: [['ab'], ['ac']], filters: false });
            worksheet.search('a');
            expect(worksheet.view.results).to.eql([0, 1]);
            action(worksheet);
            expect(worksheet.view.results).to.equal(null);
            expect(worksheet.searchInput.value).to.equal('');
        });
    }

    it('keeps its text when an error keeps the editor open, and the old results stay', () => {
        let fails = true;
        const type: Jspreadsheet.CustomEditor = {
            createCell(cell, value) {
                cell.textContent = `${value as string}`;
                return cell;
            },
            openEditor: (cell) => void cell.replaceChildren(document.createElement('input')),
            closeEditor(cell) {
                if (fails) {
                    throw new Error('not valid');
                }
                cell.textContent = 'b';
                return 'b';
            },
        };
        const worksheet = load({ columns: [{ type }], pagination: 1 });
        worksheet.search('b');
        worksheet.page(1);
        worksheet.openEditor(worksheet.getCellFromCoords(0, 2));
        expect(() => worksheet.resetFilters()).to.throw('not valid');
        expect(worksheet.view.results).to.eql([0, 2]);
        expect(worksheet.searchInput.value).to.equal('b');
        fails = false;
        worksheet.closeEditor(worksheet.editor.cell!, true);
    });
});

describe('The position in oneditionend after a handler of the save moved the cell (issue #389)', () => {
    for (const name of ['onbeforechange', 'onchange'] as const) {
        it(`is the new one after ${name}`, () => {
            const ends: unknown[] = [];
            let moves = false;
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            ['a', 'b'],
                            ['c', 'd'],
                        ],
                    },
                ],
                [name](instance: Jspreadsheet.WorksheetInstance) {
                    if (moves) {
                        moves = false;
                        instance.insertRow(1, 0, true);
                        instance.insertColumn(1, 0, true);
                    }
                },
                oneditionend: (_, cell, x, y, value, save) => void ends.push([x, y, value, save]),
            })[0];
            const cell = edit(worksheet, 0, 1, 'E');
            moves = true;
            worksheet.closeEditor(cell, true);
            expect(ends).to.eql([[1, 2, 'E', true]]);
            expect(worksheet.getCellFromCoords(1, 2)).to.equal(cell);
            expect(worksheet.getValue('B3')).to.equal('E');
        });
    }
});

describe('An open editor that a handler removed from its cell (issue #390)', () => {
    for (const column of [
        {},
        { type: 'numeric' },
        { type: 'dropdown', source: ['1', '2'] },
        { type: 'calendar' },
        { type: 'color' },
        { type: 'html' },
    ] as Jspreadsheet.Column[]) {
        it(`closes without a new value: ${column.type ?? 'text'}`, () => {
            for (const [save, content] of [
                [true, ''],
                [false, ''],
                [true, '<span></span>'],
            ] as const) {
                const ends: unknown[] = [];
                const worksheet = jspreadsheet(root, {
                    worksheets: [{ data: [['1'], ['2']], columns: [column] }],
                    oneditionend: (_, cell, x, y, value, saved) => void ends.push([x, y, value, saved]),
                })[0];
                const cell = worksheet.getCellFromCoords(0, 0);
                const { innerHTML } = cell;
                worksheet.openEditor(cell);
                // The input without its blur, as when a handler of the blur ignores it
                (cell.children[0] as HTMLElement).onblur = null;
                cell.innerHTML = content;
                worksheet.closeEditor(cell, save);
                expect(worksheet.editor.isOpen()).to.equal(false);
                expect(cell.innerHTML).to.equal(innerHTML);
                expect(worksheet.getValue('A1')).to.equal('1');
                expect(ends).to.eql([[0, 0, undefined, false]]);
                jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
            }
        });
    }
});
