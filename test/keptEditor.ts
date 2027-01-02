import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

/** The texts of the rows that show. The cell of an open editor has no text, so it gives *. */
function shown(worksheet: Worksheet) {
    return Array.from(worksheet.tbody.children as HTMLCollectionOf<HTMLElement>)
        .filter(({ style }) => style.display !== 'none')
        .map(({ children }) => children[1].textContent || '*')
        .join('');
}

describe('A search or a filter with an editor that an error keeps open (issue #376)', () => {
    /** Load the rows q and b to h. The HTML of an editor has no q. While fails is true, the editor refuses to close. */
    function load(options: Partial<Jspreadsheet.WorksheetOptions>) {
        const state = { fails: false };
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: ['q', 'b', 'c', 'd', 'e', 'f', 'g', 'h'].map((text) => [text]), columns: [{}], ...options }],
            oneditordetach() {
                if (state.fails) {
                    throw new Error('not valid');
                }
            },
        })[0];
        return { worksheet, state };
    }

    /** The number of the selected page in the pagination. */
    const selected = ({ pagination }: Worksheet) => pagination.querySelector('.jss_page_selected')?.textContent;

    it('keeps the page, and searches after the editor closed', () => {
        const { worksheet, state } = load({ pagination: 3, search: true });
        worksheet.page(1);
        worksheet.openEditor(worksheet.getCellFromCoords(0, 3));
        state.fails = true;
        expect(() => worksheet.search('q')).to.throw('not valid');
        expect(worksheet.editor.isOpen()).to.equal(true);
        expect(shown(worksheet)).to.equal('*ef');
        expect(worksheet.view.results).to.equal(null);
        expect(worksheet.view.pageNumber).to.equal(1);
        expect(selected(worksheet)).to.equal('2');
        expect(worksheet.rows.every(({ element }) => element.style.display === '')).to.equal(true);

        state.fails = false;
        worksheet.search('q');
        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(shown(worksheet)).to.equal('q');
    });

    it('keeps the results of the search before', () => {
        const { worksheet, state } = load({ search: true });
        worksheet.search('d');
        worksheet.openEditor(worksheet.getCellFromCoords(0, 3));
        state.fails = true;
        expect(() => worksheet.search('q')).to.throw('not valid');
        expect(worksheet.view.results).to.eql([3]);
        expect(shown(worksheet)).to.equal('*');
        expect(worksheet.rows[0].element.style.display).to.equal('none');
    });

    it('keeps the filter when the error comes at its reset', () => {
        const { worksheet, state } = load({ filters: true, search: true, pagination: 1 });
        worksheet.openFilter(0);
        for (const item of Array.from(worksheet.filter!.querySelectorAll<HTMLElement>('.jdropdown-item')).slice(3, 5)) {
            item.click();
        }
        worksheet.filter!.querySelector<HTMLElement & { dropdown: { close(): void } }>('.jdropdown')!.dropdown.close();
        expect(worksheet.view.results).to.eql([3, 4]);
        const text = worksheet.filter!.children[1].textContent;
        worksheet.page(1);
        worksheet.openEditor(worksheet.getCellFromCoords(0, 4));
        state.fails = true;
        expect(() => worksheet.search('q')).to.throw('not valid');
        expect(worksheet.view.results).to.eql([3, 4]);
        expect(worksheet.view.pageNumber).to.equal(1);
        expect(worksheet.view.filters[0]).to.eql(['d', 'e']);
        expect(worksheet.filter!.children[1].textContent).to.equal(text);
        expect(shown(worksheet)).to.equal('*');
    });

    it('leaves the filter empty when the list would hide the editor', () => {
        const { worksheet, state } = load({ filters: true });
        worksheet.openFilter(0);
        worksheet.filter!.querySelector<HTMLElement>('.jdropdown-item')!.click();
        worksheet.openEditor(worksheet.getCellFromCoords(0, 3));
        state.fails = true;
        const { dropdown } = worksheet.filter!.querySelector<HTMLElement & { dropdown: { close(): void } }>('.jdropdown')!;
        expect(() => dropdown.close()).to.throw('not valid');
        expect(shown(worksheet)).to.equal('qbc*efgh');
        expect(worksheet.view.filters[0]).to.equal(null);
        expect(worksheet.filter!.children[1].textContent).to.equal('\u00a0');
    });

    /** Filter the first column by some texts with its list. */
    function filter(worksheet: Worksheet, texts: string[]) {
        worksheet.openFilter(0);
        const { dropdown } = worksheet.filter!.querySelector<HTMLElement & { dropdown: { setValue(value: string[]): void; close(): void } }>('.jdropdown')!;
        dropdown.setValue(texts);
        dropdown.close();
    }

    for (const pagination of [0, 3]) {
        it(`keeps the filter when its reset leaves the editor in the table, with pagination ${pagination}`, () => {
            const { worksheet, state } = load({ filters: true, search: true, ...(pagination && { pagination }) });
            const events: unknown[] = [];
            filter(worksheet, ['b', 'c']);
            const text = worksheet.filter!.children[1].textContent;
            worksheet.openEditor(worksheet.getCellFromCoords(0, 2));
            state.fails = true;
            worksheet.parent.config.onupdateresult = (_, results) => void events.push(results);
            for (const action of [() => worksheet.search('q'), () => filter(worksheet, ['e'])]) {
                expect(action).to.throw('not valid');
                expect(worksheet.editor.isOpen()).to.equal(true);
                expect(shown(worksheet)).to.equal('b*');
                expect(worksheet.view.results).to.eql([1, 2]);
                expect(worksheet.view.filters[0]).to.eql(['b', 'c']);
                expect(worksheet.filter!.children[1].textContent).to.equal(text);
                expect(events[events.length - 1]).to.eql([1, 2]);
            }
            if (pagination) {
                expect(selected(worksheet)).to.equal('1');
                expect(worksheet.pagination.querySelectorAll('.jss_page').length).to.equal(1);
            }

            state.fails = false;
            worksheet.search('q');
            expect(shown(worksheet)).to.equal('q');
            expect(worksheet.view.filters[0]).to.equal(null);
        });
    }

    it('keeps the results of the search before with the option filters', () => {
        const { worksheet, state } = load({ filters: true, search: true });
        worksheet.hideRow(6);
        worksheet.search('d');
        worksheet.openEditor(worksheet.getCellFromCoords(0, 3));
        state.fails = true;
        expect(() => worksheet.search('q')).to.throw('not valid');
        expect(shown(worksheet)).to.equal('*');
        expect(worksheet.view.results).to.eql([3]);
    });

    it('keeps the texts of the filters when a list is open', () => {
        const { worksheet, state } = load({ filters: true, pagination: 1, columns: [{}, {}] });
        filter(worksheet, ['d', 'e']);
        const text = worksheet.filter!.children[1].textContent;
        worksheet.page(1);
        for (const column of [0, 1]) {
            worksheet.openFilter(column);
            worksheet.openEditor(worksheet.getCellFromCoords(0, 4));
            state.fails = true;
            expect(() => worksheet.resetFilters()).to.throw('not valid');
            state.fails = false;
            expect(worksheet.filter!.children[1].textContent).to.equal(text);
            expect(worksheet.filter!.children[2].textContent).to.equal('\u00a0');
            worksheet.closeEditor(worksheet.editor.cell!, false);
        }
    });

    it('keeps the texts of the filters in a search when a list is open', () => {
        const { worksheet, state } = load({ filters: true, search: true });
        for (const texts of [[], ['c', 'd']]) {
            filter(worksheet, texts);
            const text = worksheet.filter!.children[1].textContent;
            worksheet.openFilter(0);
            worksheet.openEditor(worksheet.getCellFromCoords(0, 3));
            state.fails = true;
            expect(() => worksheet.search('q')).to.throw('not valid');
            state.fails = false;
            expect(worksheet.filter!.children[1].textContent).to.equal(text);
            worksheet.closeEditor(worksheet.editor.cell!, false);
        }
    });

    it('keeps the page that a handler shows with its own search before the error', () => {
        for (const name of ['search', 'page']) {
            let searches = false;
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: ['b', 'b', 'q1', 'c', 'q2', 'q3'].map((text) => [text]), search: true, pagination: 2 }],
                oneditordetach(instance) {
                    if (searches) {
                        searches = false;
                        instance.search('q');
                        throw new Error('handler');
                    }
                },
            })[0];
            worksheet.page(1);
            worksheet.openEditor(worksheet.getCellFromCoords(0, 2));
            searches = true;
            expect(() => (name === 'search' ? worksheet.search('b') : worksheet.page(0))).to.throw('handler');
            expect(worksheet.view.results).to.eql([2, 4, 5]);
            expect(worksheet.view.pageNumber).to.equal(0);
            expect(selected(worksheet)).to.equal('1');
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
        }
    });

    it('shows all rows when a handler moves a row before the error', () => {
        let moves = false;
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: ['q', 'b', 'c', 'd', 'e', 'f'].map((text) => [text]), pagination: 2, search: true }],
            oneditordetach(instance) {
                if (moves) {
                    moves = false;
                    instance.moveRow(3, 0);
                    throw new Error('handler');
                }
            },
        })[0];
        worksheet.search('d');
        worksheet.openEditor(worksheet.getCellFromCoords(0, 3));
        moves = true;
        expect(() => worksheet.search('')).to.throw('handler');
        expect(worksheet.view.results).to.equal(null);
        worksheet.page(1);
        expect(shown(worksheet)).to.equal('bc');
        worksheet.page(0);
        expect(shown(worksheet)).to.equal('dq');
    });

    it('keeps the page and its number in a sort', () => {
        const { worksheet, state } = load({ pagination: 3 });
        worksheet.page(1);
        worksheet.openEditor(worksheet.getCellFromCoords(0, 4));
        state.fails = true;
        expect(() => worksheet.orderBy(0, 1)).to.throw('not valid');
        expect(worksheet.view.pageNumber).to.equal(1);
        expect(selected(worksheet)).to.equal('2');
        expect(worksheet.editor.isOpen()).to.equal(true);
    });
});

describe('The cell of an editor whose handler opens another one and throws (issue #374)', () => {
    it('has no class names of an editor', () => {
        let fails = false;
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a'], ['b'], ['c'], ['d']] }],
            onafterchanges(instance) {
                if (fails) {
                    fails = false;
                    instance.openEditor(instance.getCellFromCoords(0, 3));
                    throw new Error('handler');
                }
            },
        })[0];
        const cell = worksheet.getCellFromCoords(0, 1);
        worksheet.openEditor(cell);
        (cell.children[0] as HTMLInputElement).value = 'E';
        fails = true;
        expect(() => worksheet.closeEditor(cell, true)).to.throw('handler');
        expect(cell.classList.contains('editor')).to.equal(false);
        expect(cell.classList.contains('jss_editing')).to.equal(false);
        expect(cell.textContent).to.equal('E');
        expect(worksheet.editor.cell).to.equal(worksheet.getCellFromCoords(0, 3));
        expect(worksheet.editor.cell!.classList.contains('jss_editing')).to.equal(true);
        expect(root.querySelectorAll('td[tabindex="0"]').length).to.equal(1);
    });
});

describe('A handler of the save that loads the worksheet again (issue #375)', () => {
    for (const [name, action] of [
        ['page', (worksheet) => worksheet.page(0)],
        ['search', (worksheet) => worksheet.search('q')],
    ] as [string, (worksheet: Worksheet) => void][]) {
        it(`shows the first page of the new data during ${name}()`, async () => {
            let loads = false;
            let loaded: Promise<unknown> | undefined;
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: [['q'], ['b'], ['c'], ['d']], pagination: 2, search: true }],
                onafterchanges(instance) {
                    if (loads) {
                        loads = false;
                        loaded = instance.loadWorksheet(0, { data: [['n'], ['o'], ['p']], pagination: 2, search: true });
                    }
                },
            })[0];
            worksheet.page(1);
            worksheet.openEditor(worksheet.getCellFromCoords(0, 2));
            (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
            loads = true;
            action(worksheet);
            await loaded;
            expect(shown(worksheet)).to.equal('no');
            expect(worksheet.view.pageNumber).to.equal(0);
            worksheet.page(1);
            expect(shown(worksheet)).to.equal('p');
        });
    }

    it('searches, sorts and filters the new data with the option filters', () => {
        const options = { pagination: 2, filters: true, search: true };
        for (const name of ['search', 'sort', 'filter']) {
            let loads = false;
            const worksheet = jspreadsheet(root, {
                worksheets: [{ data: [['a'], ['b'], ['k'], ['k']], ...options }],
                onafterchanges(instance) {
                    if (loads) {
                        loads = false;
                        void instance.loadWorksheet(0, { data: [['n'], ['o'], ['k'], ['p']], ...options });
                    }
                },
            })[0];
            if (name === 'sort') {
                worksheet.search('k');
                worksheet.openEditor(worksheet.getCellFromCoords(0, 3));
            } else {
                worksheet.page(1);
                if (name === 'filter') {
                    worksheet.openFilter(0);
                    worksheet.filter!.querySelectorAll<HTMLElement>('.jdropdown-item')[2].click();
                }
                worksheet.openEditor(worksheet.getCellFromCoords(0, 2));
            }
            (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
            loads = true;
            if (name === 'search') {
                worksheet.search('k');
            } else if (name === 'sort') {
                worksheet.orderBy(0, 0);
            } else {
                worksheet.filter!.querySelector<HTMLElement & { dropdown: { close(): void } }>('.jdropdown')!.dropdown.close();
                expect(worksheet.filter!.children[1].textContent).to.equal('k');
            }
            expect(loads).to.equal(false, name);
            expect(shown(worksheet)).to.equal('k');
            expect(worksheet.view.results).to.eql([2]);
            expect(worksheet.searchInput.value).to.equal(name === 'filter' ? '' : 'k');
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
        }
    });
});
