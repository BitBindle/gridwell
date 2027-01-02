import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

describe('A move or a sort with an open editor that has the focus (issue #386)', () => {
    /** Load five rows, and open the editor of a cell. */
    function load(options: Partial<Jspreadsheet.WorksheetOptions> = {}, row = 2) {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: ['a', 'b', 'c', 'd', 'e'].map((text, y) => [text, 5 - y, text]), ...options }],
        })[0];
        worksheet.openEditor(worksheet.getCellFromCoords(0, row));
        return worksheet;
    }

    /** The rows that the table shows, and the columns of each row. */
    function places({ tbody }: Worksheet) {
        return Array.from(tbody.children as HTMLCollectionOf<HTMLElement>, (row) => [
            Number(row.dataset.y),
            Array.from(row.children as HTMLCollectionOf<HTMLElement>)
                .slice(1)
                .map(({ dataset }) => dataset.x)
                .join(''),
        ]);
    }

    for (const [name, action, data] of [
        ['moveRow up', (w) => w.moveRow(2, 0), 'cabde'],
        ['moveRow down', (w) => w.moveRow(2, 3), 'abdce'],
        ['moveRow to the end', (w) => w.moveRow(2, 4), 'abdec'],
        ['moveRow of another row', (w) => w.moveRow(0, 4), 'bcdea'],
        ['moveColumn to the right', (w) => w.moveColumn(0, 2), '54321'],
        ['moveColumn of another column', (w) => w.moveColumn(2, 0), 'abcde'],
        ['orderBy', (w) => w.orderBy(0, 1), 'edcba'],
        ['orderBy of another column', (w) => w.orderBy(1, 0), 'edcba'],
    ] as [string, (worksheet: Worksheet) => void, string][]) {
        it(`does not take the editor out of the table during ${name}`, () => {
            const worksheet = load();
            const { cell } = worksheet.editor;
            const observer = new MutationObserver(() => {});
            observer.observe(worksheet.tbody, { childList: true, subtree: true });
            action(worksheet);
            const removed = observer.takeRecords().flatMap(({ removedNodes }) => Array.from(removedNodes));
            observer.disconnect();
            expect(removed.some((node) => node.contains(cell))).to.equal(false);
            expect(worksheet.editor.cell).to.equal(cell);
            expect(cell!.contains(document.activeElement)).to.equal(true);
            expect(worksheet.getColumnData(0).join('')).to.equal(data);
            expect(places(worksheet)).to.eql([0, 1, 2, 3, 4].map((y) => [y, '012']));
            worksheet.closeEditor(cell!, false);
            worksheet.undo();
            expect(worksheet.getColumnData(0).join('')).to.equal('abcde');
            expect(places(worksheet)).to.eql([0, 1, 2, 3, 4].map((y) => [y, '012']));
        });
    }

    it('saves the editor when its row leaves the page', () => {
        const worksheet = load({ pagination: 3 });
        (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
        worksheet.moveRow(2, 4);
        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(worksheet.getColumnData(0).join('')).to.equal('abdeE');
        expect(places(worksheet).map(([y]) => y)).to.eql([0, 1, 2]);
    });
});

describe('A closeEditor that scrolls in the row source mode (issue #387)', () => {
    it('does not stop refreshRows', async () => {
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
            oneditionend: (_, cell, x, y, value, save) => void ends.push([x, y, save]),
        })[0];
        await new Promise((resolve) => setTimeout(resolve));
        worksheet.openEditor(worksheet.getCellFromCoords(0, 2));
        worksheet.refreshRows(0, 5);
        expect(ends).to.eql([[0, 2, false]]);
        expect(worksheet.records[2]).to.equal(undefined);
        expect(worksheet.getCellFromCoords(0, 4000).textContent).to.equal('4000');
    });
});

describe('An editor that refuses to close during a move or a sort', () => {
    for (const [name, options, page] of [
        ['pagination', { pagination: 3 }, [6]],
        ['lazy loading', { lazyLoading: true, tableOverflow: true }, Array.from({ length: 100 }, (_, k) => 20 + k)],
    ] as [string, Partial<Jspreadsheet.WorksheetOptions>, number[]][]) {
        const last = page[page.length - 1];
        for (const [action, run] of [
            ['moveRow', (w) => w.moveRow(0, last)],
            ['undo of moveRow', (w) => w.undo()],
            ['orderBy', (w) => w.orderBy(1, 1)],
        ] as [string, (worksheet: Worksheet) => void][]) {
            it(`stays in the table with its page: ${action} with ${name}`, () => {
                let refuses = true;
                let calls = 0;
                const type: Jspreadsheet.CustomEditor = {
                    createCell(cell, value) {
                        cell.textContent = `${value as string}`;
                        return cell;
                    },
                    updateCell(cell, value) {
                        cell.textContent = `${value as string}`;
                    },
                    openEditor(cell) {
                        const input = document.createElement('input');
                        cell.replaceChildren(input);
                        input.focus();
                    },
                    closeEditor() {
                        calls++;
                        if (refuses) {
                            throw new Error('not valid');
                        }
                        return 'E';
                    },
                };
                const worksheet = jspreadsheet(root, {
                    worksheets: [{ data: Array.from({ length: last + 1 }, (_, y) => [`r${y}`, y]), columns: [{ type }, { type: 'numeric' }], ...options }],
                })[0];
                if (action === 'undo of moveRow') {
                    worksheet.moveRow(last, 0);
                }
                const cell = worksheet.getCellFromCoords(0, 0);
                worksheet.openEditor(cell);
                expect(() => run(worksheet)).to.throw('not valid');
                expect(calls).to.equal(1);
                expect(worksheet.editor.cell).to.equal(cell);
                expect(cell.contains(document.activeElement)).to.equal(true);
                expect(Array.from(worksheet.tbody.children as HTMLCollectionOf<HTMLElement>, ({ dataset }) => Number(dataset.y))).to.eql(page);
                refuses = false;
                worksheet.closeEditor(cell, true);
                expect(worksheet.getValueFromCoords(0, last)).to.equal('E');
            });
        }
    }
});

describe('An editor that refuses to close during a sort of the found rows', () => {
    it('stays in the table, with the rows in the right order', () => {
        let refuses = true;
        const type: Jspreadsheet.CustomEditor = {
            createCell(cell, value) {
                cell.textContent = `${value as string}`;
                return cell;
            },
            updateCell(cell, value) {
                cell.textContent = `${value as string}`;
            },
            openEditor: (cell) => void cell.replaceChildren(document.createElement('input')),
            closeEditor() {
                if (refuses) {
                    throw new Error('not valid');
                }
                return 'E';
            },
        };
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: ['k1', 'a', 'k1', 'k1'].map((text, y) => [text, y]), columns: [{ type }, { type: 'numeric' }], search: true }],
        })[0];
        worksheet.search('k1');
        worksheet.setValue('A1', 'n');
        const cell = worksheet.getCellFromCoords(0, 0);
        worksheet.openEditor(cell);
        expect(() => worksheet.orderBy(1, 1)).to.throw('not valid');
        expect(worksheet.editor.cell).to.equal(cell);
        expect(worksheet.view.results).to.eql([0, 1, 3]);
        expect(Array.from(worksheet.tbody.children as HTMLCollectionOf<HTMLElement>, ({ dataset }) => Number(dataset.y))).to.eql([0, 1, 3]);
        refuses = false;
        worksheet.closeEditor(cell, true);
    });
});

describe('The popup of an open editor', () => {
    for (const [name, action] of [
        ['moveRow', (w) => w.moveRow(1, 2)],
        ['moveColumn', (w) => w.moveColumn(0, 1)],
        ['orderBy', (w) => w.orderBy(1, 1)],
        ['insertRow', (w) => w.insertRow(1, 0, true)],
        ['deleteRow', (w) => w.deleteRow(0, 1)],
        ['hideRow', (w) => w.hideRow(0)],
        ['showRow', (w) => w.showRow(0)],
        ['showColumn', (w) => w.showColumn(1)],
        ['setHeight', (w) => w.setHeight(0, 50)],
        ['setWidth', (w) => w.setWidth(1, 50)],
        ['setValue', (w) => w.setValue('B1', 'x\ny\nz')],
        ['setStyle', (w) => w.setStyle('B1', 'font-size', '40px')],
        ['hideIndex', (w) => w.hideIndex()],
        ['showIndex', (w) => w.showIndex()],
        ['fullscreen', (w) => w.parent.fullscreen(true)],
    ] as [string, (worksheet: Worksheet) => void][]) {
        it(`moves with its cell: ${name}`, async () => {
            for (const type of ['dropdown', 'color', 'html'] as const) {
                const worksheet = jspreadsheet(root, {
                    confirm: () => true,
                    worksheets: [
                        {
                            data: [
                                ['', 1],
                                ['', 2],
                                ['', 3],
                            ],
                            columns: [{ type, source: ['a'] } as Jspreadsheet.Column, {}],
                            tableOverflow: true,
                        },
                    ],
                })[0];
                const cell = worksheet.getCellFromCoords(0, 1);
                let left = 10;
                // jsdom has no layout
                cell.getBoundingClientRect = () => new DOMRect(left, 20, 50, 20);
                worksheet.openEditor(cell);
                const popup = cell.querySelector<HTMLElement>('.jdropdown-container, .jcolor-content, .jss_richtext')!;
                const element = cell.children[0];
                element.getBoundingClientRect = () => cell.getBoundingClientRect();
                left = 90;
                action(worksheet);
                await Promise.resolve();
                expect(popup.style.left, type).to.equal('90px');
                expect(worksheet.editor.cell).to.equal(cell);
                jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
            }
        });
    }
});
