import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

type Listener = (error: Error) => void;

/** The process of Node.js, whose types the tests do not have. */
const { process } = globalThis as unknown as {
    process: {
        listeners(name: string): Listener[];
        removeAllListeners(name: string): void;
        on(name: string, listener: Listener): void;
    };
};

describe('The rows of the view after a handler of the editor throws an error (issue #364)', () => {
    type Name = 'oneditordetach' | 'onbeforechange' | 'onchange' | 'onafterchanges' | 'oneditionend';

    /** Open an editor in a row, type E, and run an action while a handler throws. */
    function run(name: Name, options: Partial<Jspreadsheet.WorksheetOptions>, row: number, action: (worksheet: Worksheet) => void) {
        let fails = false;
        const pages: number[] = [];
        const worksheet = jspreadsheet(root, {
            confirm: () => true,
            worksheets: [{ data: ['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h'].map((text) => [text]), ...options }],
            [name]: () => {
                if (fails) {
                    fails = false;
                    throw new Error('handler');
                }
            },
            onchangepage: (_, page) => void pages.push(page),
        })[0];
        if (options.pagination) {
            worksheet.page(Math.floor(row / options.pagination));
        }
        worksheet.openEditor(worksheet.getCellFromCoords(0, row));
        (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
        pages.length = 0;
        fails = true;
        expect(() => action(worksheet)).to.throw('handler');
        expect(fails).to.equal(false);
        return { worksheet, pages };
    }

    /** The texts of the rows in the table. */
    const shown = ({ tbody }: Worksheet) => Array.from(tbody.children, (row) => row.children[1].textContent).join('');

    /** The number of the selected page in the pagination. */
    const selected = ({ pagination }: Worksheet) => pagination.querySelector('.jss_page_selected')?.textContent;

    for (const name of ['onbeforechange', 'onchange', 'onafterchanges', 'oneditionend'] as const) {
        const text = name === 'onbeforechange' ? 'e' : 'E';

        it(`shows the new page after an error in ${name}`, () => {
            const { worksheet, pages } = run(name, { pagination: 3 }, 4, (w) => w.page(0));
            expect(shown(worksheet)).to.equal('abc');
            expect(worksheet.view.pageNumber).to.equal(0);
            expect(selected(worksheet)).to.equal('1');
            expect(pages).to.eql([0]);
            expect(worksheet.getValue('A5')).to.equal(text);
        });
    }

    it('shows the rows of the page after an error in an insert', () => {
        const { worksheet } = run('onafterchanges', { pagination: 3 }, 5, (w) => w.insertRow(1, 0, true));
        expect(shown(worksheet)).to.equal('cde');
        expect(selected(worksheet)).to.equal('2');
    });

    it('shows the rows of the page after an error in an undo', () => {
        let fails = false;
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: ['a', 'b', 'c', 'd', 'e', 'f'].map((text) => [text]), pagination: 3 }],
            onafterchanges() {
                if (fails) {
                    fails = false;
                    throw new Error('handler');
                }
            },
        })[0];
        worksheet.deleteRow(0, 1);
        worksheet.openEditor(worksheet.getCellFromCoords(0, 2));
        (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'D';
        fails = true;
        expect(() => worksheet.undo()).to.throw('handler');
        expect(shown(worksheet)).to.equal('abc');
        expect(worksheet.getColumnData(0)).to.eql(['a', 'b', 'c', 'D', 'e', 'f']);
    });

    it('shows the results after an error in a search', () => {
        const data = [['a'], ['b'], ['c'], ['d'], ['e'], ['qqq']];
        const { worksheet } = run('onafterchanges', { data, pagination: 3, search: true }, 4, (w) => w.search('qqq'));
        expect(shown(worksheet)).to.equal('qqq');
        expect(worksheet.view.results).to.eql([5]);
        expect(selected(worksheet)).to.equal('1');
    });

    it('shows the rows of the lazy loading after an error', () => {
        const data = Array.from({ length: 300 }, (_, y) => [`${y} `]);
        const { worksheet } = run('onafterchanges', { data, lazyLoading: true, tableOverflow: true }, 4, (w) => w.view.loadPage(2));
        expect(shown(worksheet)).to.equal(data.slice(200).flat().join(''));
    });

    it('shows the results of a filter and a search after an error', () => {
        const data = [['a'], ['b'], ['c'], ['d'], ['e'], ['qqq']];
        const options = { data, pagination: 3, search: true, filters: true };
        const { worksheet } = run('onafterchanges', options, 4, (w) => w.search('qqq'));
        expect(shown(worksheet)).to.equal('qqq');
    });

    it('goes on with the lazy loading after an error during a scroll', async () => {
        const data = Array.from({ length: 300 }, (_, y) => [`${y} `]);
        const { worksheet } = run('onafterchanges', { data, lazyLoading: true, tableOverflow: true }, 4, (w) => w.view.loadDown());
        expect(worksheet.tbody.children.length).to.equal(100);
        expect(worksheet.tbody.children[0]).to.equal(worksheet.rows[30].element);

        // The timer of the scroll is for all worksheets of the page
        const listeners = process.listeners('uncaughtException');
        process.removeAllListeners('uncaughtException');
        const errors: string[] = [];
        process.on('uncaughtException', (error) => void errors.push(error.message));
        try {
            const scroll = async () => {
                worksheet.view.wheel(new WheelEvent('wheel', { deltaY: 10 }));
                await new Promise((resolve) => setTimeout(resolve, 150));
            };
            const { config } = worksheet.parent;
            worksheet.openEditor(worksheet.getCellFromCoords(0, 31));
            (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'F';
            config.onafterchanges = () => {
                config.onafterchanges = undefined;
                throw new Error('scroll');
            };
            await scroll();
            expect(errors).to.eql(['scroll']);
            expect(worksheet.tbody.children[0]).to.equal(worksheet.rows[60].element);
            await scroll();
            expect(worksheet.tbody.children[0]).to.equal(worksheet.rows[90].element);
        } finally {
            process.removeAllListeners('uncaughtException');
            for (const listener of listeners) {
                process.on('uncaughtException', listener);
            }
        }
    });

    it('throws the first error when onchangepage throws too', () => {
        const { worksheet } = run('onafterchanges', { pagination: 3 }, 4, (w) => {
            w.parent.config.onchangepage = () => {
                throw new Error('page');
            };
            w.page(0);
        });
        expect(shown(worksheet)).to.equal('abc');
    });

    it('shows the page of the call when the handler shows another one and opens the cell again', () => {
        let ends = false;
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: ['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h'].map((text) => [text]), pagination: 3 }],
            oneditionend(instance, cell) {
                if (ends) {
                    ends = false;
                    instance.moveRow(7, 3);
                    instance.page(1);
                    instance.openEditor(cell);
                    throw new Error('handler');
                }
            },
        })[0];
        worksheet.page(2);
        worksheet.openEditor(worksheet.getCellFromCoords(0, 7));
        (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'H';
        ends = true;
        expect(() => worksheet.page(0)).to.throw('handler');
        expect(shown(worksheet)).to.equal('abc');
        expect(worksheet.view.pageNumber).to.equal(0);
        expect(selected(worksheet)).to.equal('1');
        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(worksheet.getColumnData(0)).to.eql(['a', 'b', 'c', 'H', 'd', 'e', 'f', 'g']);
    });

    describe('with frozen rows and lazy loading', () => {
        const options = {
            data: Array.from({ length: 300 }, (_, y) => [`a${y}`, y]),
            lazyLoading: true,
            tableOverflow: true,
            freezeRows: 3,
        };
        const positions = ({ tbody }: Worksheet) => Array.from(tbody.children, (row) => Number(row.getAttribute('data-y')));
        const first = (count: number) => Array.from({ length: count }, (_, y) => y);

        it('shows the first rows after an error in a sort and in its undo', () => {
            const { worksheet } = run('onafterchanges', options, 10, (w) => w.orderBy(0, 1));
            expect(positions(worksheet)).to.eql(first(100));
            expect(worksheet.tbody.children[0].children[1].textContent).to.equal('a99');
            // The step of the save comes after the one of the sort
            worksheet.undo();
            worksheet.undo();
            expect(positions(worksheet)).to.eql(first(100));
            expect(worksheet.getValue('A11')).to.equal('a10');
        });

        it('shows the first rows after an error in the undo of a sort', () => {
            let fails = false;
            const worksheet = jspreadsheet(root, {
                worksheets: [options],
                onafterchanges() {
                    if (fails) {
                        fails = false;
                        throw new Error('handler');
                    }
                },
            })[0];
            worksheet.orderBy(0, 1);
            worksheet.openEditor(worksheet.getCellFromCoords(0, 50));
            (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
            fails = true;
            expect(() => worksheet.undo()).to.throw('handler');
            expect(positions(worksheet)).to.eql(first(100));
            expect(worksheet.tbody.children[0].children[1].textContent).to.equal('a0');
        });

        it('keeps the row that leaves the frozen rows out of the view after an error in an insert', () => {
            const { worksheet } = run('onafterchanges', options, 2, (w) => {
                w.view.loadPage(2);
                expect(positions(w).slice(0, 4)).to.eql([0, 1, 2, 203]);
                w.insertRow(1, 0, true);
            });
            expect(positions(worksheet).slice(0, 4)).to.eql([0, 1, 2, 204]);
        });
    });

    it('keeps the rows and the filter closed when the error of a search keeps the editor open', () => {
        const { worksheet } = run('oneditordetach', { search: true, filters: true, columns: [{}], pagination: 3 }, 4, (w) => w.search('a'));
        expect(worksheet.editor.isOpen()).to.equal(true);
        expect(shown(worksheet)).to.include('d');
        expect((worksheet.editor.cell!.parentNode as HTMLElement).style.display).to.equal('');
        expect(worksheet.tbody.contains(worksheet.editor.cell)).to.equal(true);
    });

    it('applies the filter of the list after an error', () => {
        const { worksheet } = run('onafterchanges', { filters: true, columns: [{}], pagination: 3 }, 4, (w) => {
            const { cell } = w.editor;
            w.closeEditor(cell!, false);
            w.openFilter(0);
            const [item] = w.filter!.querySelectorAll<HTMLElement>('.jdropdown-item');
            item.click();
            w.openEditor(cell!);
            (w.editor.cell!.children[0] as HTMLInputElement).value = 'E';
            w.filter!.querySelector<HTMLElement & { dropdown: { close(): void } }>('.jdropdown')!.dropdown.close();
        });
        expect(shown(worksheet)).to.equal('a');
        expect(worksheet.filter!.children[1].textContent).to.equal('a');
        expect(worksheet.filter!.children[1].classList.contains('jss_filter_open')).to.equal(false);
    });

    it('throws the error of a handler that starts a search during a load of the lazy loading', () => {
        let fails = false;
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: Array.from({ length: 300 }, (_, y) => [`a${y}`]), lazyLoading: true, tableOverflow: true, search: true }],
            onafterchanges(instance) {
                if (fails) {
                    fails = false;
                    instance.search('a29');
                    throw new Error('handler');
                }
            },
        })[0];
        worksheet.openEditor(worksheet.getCellFromCoords(0, 5));
        (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
        fails = true;
        expect(() => worksheet.view.loadDown()).to.throw('handler');
        expect(shown(worksheet)).to.equal('a29a290a291a292a293a294a295a296a297a298a299');
    });

    it('ends a load of the lazy loading when a handler changes what the table shows', () => {
        const positions = ({ tbody }: Worksheet) => Array.from(tbody.children, (row) => Number(row.getAttribute('data-y')));
        const cases: [(worksheet: Worksheet) => void, number[]][] = [
            [(w) => w.search('E'), [5]],
            [(w) => void w.view.loadPage(1), Array.from({ length: 100 }, (_, y) => y + 100)],
            [(w) => void w.moveRow(200, 0), []],
        ];
        for (const [handler, rows] of cases) {
            for (const fails of [true, false]) {
                let runs = false;
                const worksheet = jspreadsheet(root, {
                    worksheets: [{ data: Array.from({ length: 300 }, (_, y) => [`${y}`]), lazyLoading: true, tableOverflow: true, search: true }],
                    onafterchanges(instance) {
                        if (runs) {
                            runs = false;
                            handler(instance as Worksheet);
                            if (fails) {
                                throw new Error('handler');
                            }
                        }
                    },
                })[0];
                worksheet.openEditor(worksheet.getCellFromCoords(0, 5));
                (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
                runs = true;
                if (fails) {
                    expect(() => worksheet.view.loadDown()).to.throw('handler');
                } else {
                    worksheet.view.loadDown();
                }
                expect(runs).to.equal(false);
                const attached = positions(worksheet);
                if (rows.length) {
                    expect(attached).to.eql(rows);
                }
                // The rows are next to each other, also after the next load
                worksheet.view.loadDown();
                for (const shown of [attached, positions(worksheet)]) {
                    expect(shown).to.eql(shown.map((_, k) => shown[0] + k));
                }
                jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
            }
        }
    });

    it('keeps the page that a custom editor shows when its closeEditor inserts a row and throws', () => {
        let fails = false;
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
                if (fails) {
                    fails = false;
                    instance.insertRow(1, 7);
                    throw new Error('handler');
                }
                return 'E';
            },
        };
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: ['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h'].map((text) => [text]), columns: [{ type }], pagination: 3 }],
        })[0];
        worksheet.openEditor(worksheet.getCellFromCoords(0, 0));
        fails = true;
        expect(() => worksheet.page(1)).to.throw('handler');
        expect(shown(worksheet)).to.equal('def');
        expect(worksheet.view.pageNumber).to.equal(1);
        expect(selected(worksheet)).to.equal('2');
    });

    it('throws the first error when the handler opens an editor that stays open', () => {
        let count = 0;
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: ['a', 'b', 'c', 'd', 'e', 'f'].map((text) => [text]), pagination: 3 }],
            oneditordetach(instance) {
                count++;
                if (count === 1) {
                    instance.closeEditor(instance.editor.cell!, true);
                    instance.openEditor(instance.getCellFromCoords(0, 1));
                }
                throw new Error(`handler ${count}`);
            },
        })[0];
        worksheet.openEditor(worksheet.getCellFromCoords(0, 0));
        expect(() => worksheet.page(1)).to.throw('handler 1');
        expect(count).to.equal(2);
        // The cell with the editor has no text
        expect(shown(worksheet)).to.equal('ac');
    });

    it('keeps the page when the error keeps the editor open', () => {
        const { worksheet, pages } = run('oneditordetach', { pagination: 3 }, 4, (w) => w.page(0));
        expect(worksheet.editor.isOpen()).to.equal(true);
        expect(worksheet.view.pageNumber).to.equal(1);
        expect(selected(worksheet)).to.equal('2');
        expect(pages).to.eql([]);
        worksheet.closeEditor(worksheet.editor.cell!, true);
        expect(shown(worksheet)).to.equal('dEf');
        worksheet.page(0);
        expect(shown(worksheet)).to.equal('abc');
    });
});
