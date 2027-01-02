import { translate } from '../utils/dictionary.js';
import { Dropdown } from '../utils/dropdown.js';
import { getIdFromColumnName } from '../utils/internalHelpers.js';
import libraryBase from '../utils/libraryBase.js';
import type jspreadsheet from '../jspreadsheet';
import type { CellValue } from '../jspreadsheet';
import type { Worksheet } from '../types/internal';
import { Errors } from '../utils/errors.js';
import { askConfirm } from '../utils/dialogs.js';
import { applyZoom, toScreen, zoomOf } from '../utils/zoom.js';

/**
 * The row that a load of the lazy loading keeps in place, and its offsetTop: the last row that shows for a load at the
 * bottom, the first row after the frozen rows that shows for a load at the top. A hidden row has no offsetParent. Without
 * a row that shows, the result is null.
 */
function anchorRow(tbody: HTMLTableSectionElement, last: boolean, frozen: number) {
    const rows = tbody.children as HTMLCollectionOf<HTMLTableRowElement>;
    // A frozen row sticks at the top, so it does not move with the other rows
    for (let k = 0; k < rows.length - frozen; k++) {
        const row = rows[last ? rows.length - 1 - k : frozen + k];
        if (row.offsetParent !== null) {
            return { row, top: row.offsetTop };
        }
    }
    return null;
}

/** Whether two lists have the same items in the same order. */
function isSame(a: ArrayLike<unknown>, b: ArrayLike<unknown>) {
    return a.length === b.length && Array.from(a).every((item, k) => item === b[k]);
}

/** The filters, and the cells of the filters with their texts. */
interface FilterState {
    filters: View['filters'];
    cells: Element[];
    texts: (string | null)[];
    /** The text in the search box. */
    query: string;
}

/** What the worksheet shows before a search or a filter. */
interface ViewState extends FilterState {
    results: number[] | null;
    page: number;
    rows: Worksheet['rows'];
    /** The display of each row. */
    displays: string[];
    /** The rows in the table body. */
    body: Element[];
}

/**
 * Which rows a worksheet shows: the search, the filters, the pagination, the order of the rows, the lazy loading and the scrolling. It
 * keeps the rows that a search or the filters found, the values of the filters and the page.
 *
 * Each worksheet has one, as worksheet.view. The public methods search, resetSearch, openFilter, resetFilters, page,
 * whichPage, quantiyOfPages and orderBy call it.
 */
export class View {
    readonly worksheet: Worksheet;

    /**
     * The indexes of the rows that a search or the filters found, or null when the worksheet shows every row. The rows of
     * an insert, and the rows that an undo of a delete gives back, also join the results.
     */
    results: number[] | null = null;

    /** The scroll position from the top at the last scroll, so the fill handle is checked only for a vertical scroll. */
    private lastScrollTop = 0;

    /** The values that each column is filtered by, by column index. null or a missing entry is a column without filter. */
    filters: (string[] | null)[] = [];

    /** The page that the worksheet shows, from 0, when it has pagination. */
    pageNumber = 0;

    /** Close the open list of a filter without a change of the filter. Null while no list is open. */
    private closeList: (() => void) | null = null;

    /** How often showRows put rows in the table body. A change shows that a handler of a save showed other rows. */
    private shows = 0;

    /** The scroll position after the last check or load of the lazy loading. A change of it gives the direction of a scroll. */
    private lazyScrollTop = 0;

    /** The direction of the last wheel event since the last check of the lazy loading: 1 down, -1 up, 0 none. */
    private lazyWheel = 0;

    constructor(worksheet: Worksheet) {
        this.worksheet = worksheet;
    }

    /**
     * Search
     * @param query - The text to find. An empty text shows all rows again.
     */
    search(query: string) {
        const worksheet = this.worksheet;
        const errors = new Errors();
        let keep: (() => void) | undefined;

        // Reset any filter
        if (worksheet.options.filters) {
            // An open list gives its cell the text of the filter back
            this.closeList?.();
            const before = this.getState();
            keep = () => void this.giveBack(before);
            // The user can be typing in the search box, so its text and its caret stay
            this.resetFiltersFirst(errors, true);
            // A handler of the save of the editor can load the worksheet again. Then the search finds rows of the new data.
            if (worksheet.view !== this) {
                errors.run(() => worksheet.view.search(query));
                errors.throwFirst();
                return;
            }
            // A handler of the save of the editor can have started another search, which stays
            if (!query && this.results) {
                errors.throwFirst();
                return;
            }
        }

        // Reset selection
        worksheet.resetSelection();

        if (worksheet.searchInput.value !== (query || '')) {
            worksheet.searchInput.value = query || '';
        }

        errors.run(() => this.showResults(() => (query ? this.find(query) : null), keep));
        errors.throwFirst();
    }

    /**
     * The rows with a text in their data or in what their cells show.
     * @param query - The text.
     */
    private find(query: string) {
        const { editor, merges, options, records } = this.worksheet;
        const parsedQuery = new RegExp(query.replace(/[-[\]{}()*+?.,\\^$|#\s]/g, '\\$&'), 'i');
        const found = new Set<number>();
        // A merged range adds all its rows, so the rows get their order at the end
        for (const [y, row] of options.data.entries()) {
            const isFound = row.some(
                (value, x) => parsedQuery.test(`${value}`.toLowerCase()) || parsedQuery.test(editor.getText(records[y][x].element).toLowerCase())
            );
            if (!isFound) {
                continue;
            }
            const ranges = merges.isRowMerged(y);
            if (!ranges.length) {
                found.add(y);
            }
            for (const name of ranges) {
                const [, first] = getIdFromColumnName(name);
                for (let j = 0; j < options.mergeCells![name][1]; j++) {
                    found.add(first + j);
                }
            }
        }
        return [...found].sort((a, b) => a - b);
    }

    /**
     * Reset search
     */
    resetSearch() {
        const worksheet = this.worksheet;

        worksheet.searchInput.value = '';
        // A handler of the save of the editor can start another search, which stays
        worksheet.search('');
    }

    /** Forget the results of a search that finds all rows, before the rows change. Other results can be of a new search. */
    dropFullResults() {
        if (this.results?.length === this.worksheet.rows.length) {
            this.results = null;
            this.worksheet.searchInput.value = '';
        }
    }

    /**
     * Open the column filter
     */
    openFilter(columnId: number) {
        const worksheet = this.worksheet;

        if (!worksheet.options.filters) {
            console.log('Jspreadsheet: filters not enabled.');
        } else {
            // Make sure is integer
            columnId = parseInt(columnId);
            // The list is open already
            if (worksheet.filter!.children[columnId + 1]?.querySelector('.jdropdown')) {
                return;
            }
            // Only one list is open
            this.closeList?.();
            // Reset selection
            worksheet.resetSelection();
            // Load options
            let optionsFiltered = [];
            if (worksheet.options.columns[columnId].type === 'checkbox') {
                optionsFiltered.push({ id: 'true', name: 'True' });
                optionsFiltered.push({ id: 'false', name: 'False' });
            } else {
                // Labels by value. An array used as a map, as before.
                const options = [] as unknown as Record<string, string>;
                let hasBlanks = false;
                for (let j = 0; j < worksheet.options.data.length; j++) {
                    const k = worksheet.options.data[j][columnId];
                    // The text of the cell, which the dropdown shows as text
                    const v = worksheet.editor.getText(worksheet.records[j][columnId].element);
                    if (k && v) {
                        options[k as string] = v;
                    } else {
                        hasBlanks = true;
                    }
                }
                optionsFiltered = [];
                for (const [id, name] of Object.entries(options)) {
                    optionsFiltered.push({ id, name });
                }
                // Has blank options
                if (hasBlanks) {
                    optionsFiltered.push({ id: '', name: translate('(Blanks)') });
                }
            }

            // The cell of the filter, which shows the dropdown while it is open
            const filterCell = worksheet.filter!.children[columnId + 1] as HTMLElement;
            const previous = filterCell.textContent;
            function restore(text: string | null) {
                filterCell.textContent = text;
                filterCell.style.paddingLeft = '';
                filterCell.style.paddingRight = '';
                filterCell.style.overflow = '';
                filterCell.classList.remove('jss_filter_open');
            }

            const div = document.createElement('div');
            filterCell.textContent = '';
            filterCell.appendChild(div);
            filterCell.style.paddingLeft = '0px';
            filterCell.style.paddingRight = '0px';
            filterCell.style.overflow = 'initial';
            filterCell.classList.add('jss_filter_open');

            const dropdown = new Dropdown(div, {
                data: optionsFiltered,
                multiple: true,
                autocomplete: true,
                value: worksheet.view.filters[columnId] !== undefined ? worksheet.view.filters[columnId] : null,
                width: '100%',
                position: worksheet.options.tableOverflow === true || worksheet.parent.config.fullscreen === true,
                onclose: () => {
                    this.closeList = null;
                    // An insert or a delete can have moved the column since the list opened
                    const x = Number(filterCell.getAttribute('data-x'));
                    const errors = new Errors();
                    const before = this.getState();
                    try {
                        this.resetFiltersFirst(errors);
                    } catch (error) {
                        // The error keeps an editor open, so the filters stay as they were
                        restore(previous);
                        throw error;
                    }
                    const values = dropdown.getValue(true);
                    const text = dropdown.getText();
                    restore(text);
                    const { view } = worksheet;
                    if (view === this) {
                        this.filters[x] = values;
                        // A handler of the save can have started a search, whose results the filter replaces
                        worksheet.searchInput.value = '';
                        errors.run(() =>
                            this.applyFilter(x, false, () => {
                                if (this.giveBack(before)) {
                                    restore(previous);
                                } else if (!this.results) {
                                    this.filters[x] = null;
                                    restore('\u00a0');
                                }
                            })
                        );
                    } else {
                        // A handler of the save of the editor loaded the worksheet again. Then the filter is for the new data.
                        const cell = worksheet.filter?.children[x + 1];
                        if (cell) {
                            view.filters[x] = values;
                            cell.textContent = text;
                            errors.run(() => view.closeFilter(x));
                        }
                    }
                    worksheet.selection.refresh();
                    errors.throwFirst();
                },
                // Escape leaves the filters as they were
                oncancel: () => {
                    this.closeList = null;
                    restore(previous);
                },
            });
            dropdown.header.setAttribute('aria-label', worksheet.accessibility.getLabelText('filterColumn', worksheet.getHeader(columnId)));
            dropdown.open();
            this.closeList = () => {
                this.closeList = null;
                dropdown.close(true);
                restore(previous);
            };
        }
    }

    closeFilter(columnId?: number) {
        if (this.filters.some((filter) => filter?.length)) {
            // The rows of the filter replace the results of a search
            this.worksheet.searchInput.value = '';
        }
        this.applyFilter(columnId);
    }

    /**
     * Show the rows that a filter chooses. Without a match, all rows show.
     * @param columnId - The column of the filter. Without it, the last column with a filter.
     * @param keepEmpty - Show no row without a match.
     * @param keep - Runs when an error keeps the editor open, after the rows from before are back.
     */
    private applyFilter(columnId?: number, keepEmpty = false, keep?: () => void) {
        const worksheet = this.worksheet;

        if (!columnId) {
            for (let i = 0; i < worksheet.filter!.children.length; i++) {
                if (worksheet.view.filters[i]?.length) {
                    columnId = i;
                }
            }
        }

        // Search filter
        function search(query: string[], x: number, y: number) {
            for (const term of query) {
                const value = `${worksheet.options.data[y][x]}`;
                const { element } = worksheet.records[y][x];
                // A cell with only an image or an icon has no text, and is not blank
                if (term === value || (term === '' ? worksheet.editor.isBlank(element) : term === worksheet.editor.getText(element))) {
                    return true;
                }
            }
            return false;
        }

        const query = worksheet.view.filters[columnId!];
        // An application can call this without a filter
        if (!query) {
            this.showResults(() => this.results, keep);
            return;
        }
        this.showResults(() => {
            const results: number[] = [];
            for (let j = 0; j < worksheet.options.data.length; j++) {
                if (search(query, columnId!, j)) {
                    results.push(j);
                }
            }
            return results.length || keepEmpty ? results : null;
        }, keep);
    }

    /**
     * Reset the filters before a search or a new filter, which goes on when a handler of the save of the editor throws an error.
     * It does not when the error keeps the editor open, so that the row of the editor stays in the table.
     * @param errors - Gets the error.
     * @param keepsText - Keep the text of the search box, for a search.
     */
    private resetFiltersFirst(errors: Errors, keepsText = false) {
        let isKept = false;
        try {
            this.removeFilters(() => {
                isKept = true;
            }, keepsText);
        } catch (error) {
            if (isKept) {
                throw error;
            }
            errors.keep(error);
        }
    }

    resetFilters() {
        this.removeFilters();
    }

    /**
     * Remove the filters, and show all rows.
     * @param keep - Runs when an error keeps the editor open, after the rows and the filters from before are back.
     * @param keepsText - Keep the text of the search box, for a search.
     */
    private removeFilters(keep?: () => void, keepsText = false) {
        // An open list gives its cell the text of the filter back
        this.closeList?.();
        const { results } = this;
        const filters = this.getFilterState();
        this.clearFilters();
        if (!keepsText) {
            // The results of a search go too
            this.worksheet.searchInput.value = '';
        }
        this.showResults(
            () => null,
            () => {
                // The filters stay with their rows
                if (this.results === results) {
                    this.giveFiltersBack(filters);
                }
                keep?.();
            }
        );
    }

    /** The filters and their texts, for giveFiltersBack. */
    private getFilterState(): FilterState {
        const cells = Array.from(this.worksheet.filter?.children ?? []);
        return {
            filters: [...this.filters],
            cells,
            texts: cells.map(({ textContent }) => textContent),
            query: this.worksheet.searchInput.value,
        };
    }

    /** What the worksheet shows, for giveBack. */
    private getState(): ViewState {
        const { rows, tbody } = this.worksheet;
        return {
            ...this.getFilterState(),
            results: this.results,
            page: this.pageNumber,
            rows: [...rows],
            displays: rows.map(({ element }) => element.style.display),
            body: Array.from(tbody.children),
        };
    }

    /** Give the filters and their texts back, unless a handler changed the columns. The search box keeps the text of a new search. */
    private giveFiltersBack({ filters, cells, texts, query }: FilterState) {
        this.worksheet.searchInput.value ||= query;
        if (isSame(this.worksheet.filter?.children ?? [], cells)) {
            this.filters = filters;
            for (const [k, cell] of cells.entries()) {
                cell.textContent = texts[k];
            }
        }
    }

    /**
     * Show the rows from before a search or a filter again. The reset of the old filter worked, but then an error kept the
     * editor open.
     * @returns False when all rows stay, because a handler changed the rows or started a search, or because the rows from
     * before do not have the editor.
     */
    private giveBack(before: ViewState) {
        const { worksheet } = this;
        const { editor, merges, options, rows, selection, tbody } = worksheet;
        if (this.results || !isSame(rows, before.rows) || !before.body.includes(editor.cell!.parentNode as Element)) {
            return false;
        }
        const attached = options.lazyLoading === true ? this.attachedRows() : null;
        this.giveFiltersBack(before);
        this.results = before.results;
        this.pageNumber = before.page;
        for (const [j, { element }] of rows.entries()) {
            // The reset showed all rows, so a handler hid the others
            if (element.style.display === '') {
                element.style.display = before.displays[j];
            }
        }
        this.placeRows(before.body);
        merges.place();
        selection.updateTabStop();
        if (options.pagination! > 0) {
            this.updatePagination();
        }
        selection.updateCorner();
        // The reset told the application that all rows show
        if (before.results) {
            worksheet.dispatch('onupdateresult', worksheet, before.results);
        }
        if (attached) {
            this.attached(attached);
        }
        return true;
    }

    /** Remove the filters and their texts, and close an open list. The rows that show stay as they are. */
    clearFilters() {
        this.closeList?.();
        const { filter, options } = this.worksheet;
        if (options.filters) {
            for (let i = 0; i < filter!.children.length; i++) {
                filter!.children[i].innerHTML = '&nbsp;';
                this.filters[i] = null;
            }
        }
    }

    /**
     * Which page the row is
     */
    whichPage(row: number) {
        const worksheet = this.worksheet;

        // Search
        if ((worksheet.options.search === true || worksheet.options.filters === true) && worksheet.view.results) {
            row = worksheet.view.results.indexOf(row);
        }

        return Math.ceil((parseInt(row) + 1) / parseInt(worksheet.options.pagination)) - 1;
    }

    /**
     * Update the pagination
     */
    updatePagination() {
        const worksheet = this.worksheet;

        // Reset container
        worksheet.pagination.children[0].innerHTML = '';
        worksheet.pagination.children[1].innerHTML = '';

        // Start pagination
        if (worksheet.options.pagination) {
            // Searchable
            let results: number;

            if ((worksheet.options.search === true || worksheet.options.filters === true) && worksheet.view.results) {
                results = worksheet.view.results.length;
            } else {
                results = worksheet.rows.length;
            }

            if (!results) {
                // No records found
                worksheet.pagination.children[0].innerHTML = translate('No records found');
            } else {
                // Pagination container
                const quantyOfPages = Math.ceil(results / worksheet.options.pagination);

                let startNumber, finalNumber;

                if (worksheet.view.pageNumber < 6) {
                    startNumber = 1;
                    finalNumber = quantyOfPages < 10 ? quantyOfPages : 10;
                } else if (quantyOfPages - worksheet.view.pageNumber < 5) {
                    startNumber = quantyOfPages - 9;
                    finalNumber = quantyOfPages;
                    if (startNumber < 1) {
                        startNumber = 1;
                    }
                } else {
                    startNumber = worksheet.view.pageNumber - 4;
                    finalNumber = worksheet.view.pageNumber + 5;
                }

                // First
                if (startNumber > 1) {
                    const paginationItem = document.createElement('div');
                    paginationItem.className = 'jss_page';
                    paginationItem.innerHTML = '<';
                    paginationItem.title = '1';
                    worksheet.pagination.children[1].appendChild(paginationItem);
                }

                // Get page links
                for (let i = startNumber; i <= finalNumber; i++) {
                    const paginationItem = document.createElement('div');
                    paginationItem.className = 'jss_page';
                    paginationItem.innerHTML = String(i);
                    worksheet.pagination.children[1].appendChild(paginationItem);

                    if (worksheet.view.pageNumber === i - 1) {
                        paginationItem.classList.add('jss_page_selected');
                    }
                }

                // Last
                if (finalNumber < quantyOfPages) {
                    const paginationItem = document.createElement('div');
                    paginationItem.className = 'jss_page';
                    paginationItem.innerHTML = '>';
                    paginationItem.title = String(quantyOfPages);
                    worksheet.pagination.children[1].appendChild(paginationItem);
                }

                // Text
                function format(format: string, ...args: number[]): string {
                    return format.replace(/{(\d+)}/g, (match: string, number: number) => {
                        return typeof args[number] !== 'undefined' ? String(args[number]) : match;
                    });
                }

                worksheet.pagination.children[0].innerHTML = format(translate('Showing page {0} of {1} entries'), worksheet.view.pageNumber + 1, quantyOfPages);
            }
        }
    }

    /**
     * Go to page
     */
    page(pageNumber: number) {
        const worksheet = this.worksheet;

        const oldPage = worksheet.view.pageNumber;

        // Per page
        const quantityPerPage = parseInt(worksheet.options.pagination);
        if (!(quantityPerPage > 0) || Number.isNaN(Number(pageNumber ?? -1))) {
            return;
        }

        const last = pageNumber == null || pageNumber === -1;

        // The rows of the page. An open editor in a row that leaves the page detaches.
        this.showRows(
            () => {
                // A handler of its save can delete the rows of the page, or show another page
                if (last) {
                    pageNumber = Math.max(0, this.countPages() - 1);
                } else {
                    pageNumber = Math.max(0, Math.min(pageNumber, this.countPages() - 1));
                }
                worksheet.view.pageNumber = pageNumber;
                return this.getShownRows(pageNumber * quantityPerPage, pageNumber * quantityPerPage + quantityPerPage);
            },
            () => {
                // The tab stop of the grid can be in a row of the old page
                worksheet.selection.updateTabStop();

                this.updatePagination();

                // Update corner position
                worksheet.selection.updateCorner();

                // Events. setData sets the page number of a worksheet with pagination.
                worksheet.dispatch('onchangepage', worksheet, pageNumber, oldPage, worksheet.options.pagination!);
            }
        );
    }

    /**
     * Change the results of a search or a filter after an insert or a delete of rows. The other rows keep their place in
     * the results, and new rows show.
     * @param rowIndex - The first row that the action adds or removes.
     * @param count - The number of new rows, or minus the number of removed rows.
     */
    shiftResults(rowIndex: number, count: number) {
        const results = this.results;
        if (!results) {
            return;
        }
        const end = count > 0 ? rowIndex : rowIndex - count;
        const shifted = results.filter((row) => row < rowIndex || row >= end).map((row) => (row >= end ? row + count : row));
        if (count > 0) {
            const place = shifted.findIndex((row) => row >= rowIndex);
            const added = Array.from({ length: count }, (value, i) => rowIndex + i);
            shifted.splice(place < 0 ? shifted.length : place, 0, ...added);
        }
        this.results = shifted;
    }

    /**
     * Give back the display of rows that leave the worksheet while a search or a filter hides them. An undo or a redo can
     * bring them back after the results change, and then they show. A row of the results keeps a display of hideRow.
     * @param rowIndex - The first row that leaves.
     * @param count - The number of rows that leave.
     */
    releaseRows(rowIndex: number, count: number) {
        const worksheet = this.worksheet;
        const results = this.results;
        if (!results) {
            return;
        }
        const shown = new Set(results);
        for (let j = rowIndex; j < rowIndex + count; j++) {
            if (!shown.has(j)) {
                worksheet.rows[j].element.style.display = '';
            }
        }
    }

    /**
     * Put new rows in the table body while a search or a filter gives results. The rows go next to the rows of the
     * results around them that the body has, and stay out of the body when it has none there.
     * @param rowIndex - The first new row.
     * @param count - The number of new rows.
     */
    placeResultRows(rowIndex: number, count: number) {
        const worksheet = this.worksheet;
        const results = this.results!;
        const k = results.indexOf(rowIndex);
        const next = worksheet.rows[results[k + count]];
        const previous = k > 0 ? worksheet.rows[results[k - 1]] : undefined;
        const before = next?.element.parentNode === worksheet.tbody ? next.element : null;
        const after = !before && previous?.element.parentNode === worksheet.tbody ? previous.element : null;
        // Each row goes before the same row, so the rows keep their order
        const place = before || after?.nextSibling || null;
        for (let j = rowIndex; j < rowIndex + count; j++) {
            const element = worksheet.rows[j].element;
            if (before || after || (!next && !previous)) {
                worksheet.tbody.insertBefore(element, place);
            }
        }
    }

    /**
     * Show the rows of the current page again after a change of the rows. When a delete removed the current page, the
     * last page shows.
     */
    refreshPage() {
        this.page(Math.min(this.pageNumber, Math.max(0, this.countPages() - 1)));
    }

    /**
     * Show rows after a move or a sort. When an error keeps the editor open, the page of its row shows instead, so that the editor
     * stays in the table.
     * @param show - Shows the rows.
     */
    followEditor(show: () => void) {
        const { editor, options } = this.worksheet;
        const { cell, opens } = editor;
        try {
            show();
        } catch (error) {
            // The results are positions, or the rows themselves
            const { rows } = this.worksheet;
            const row =
                editor.isKept(cell, opens) && this.worksheet.view === this
                    ? (this.getResults() as unknown[]).findIndex((row) => row === editor.y || row === rows[editor.y])
                    : -1;
            if (row >= 0) {
                if (options.pagination! > 0) {
                    this.page(Math.floor(row / options.pagination!));
                } else if (options.lazyLoading === true) {
                    this.loadPage(Math.floor(row / 100));
                } else {
                    // The same rows, in their new order
                    this.placeRows(this.getShownRows(0, rows.length));
                }
            }
            throw error;
        }
    }

    countPages() {
        return Math.ceil(this.countResults() / this.worksheet.options.pagination!);
    }

    /** The number of rows in the results of the search or the filter, or of all rows. */
    private countResults() {
        const { options, rows, view } = this.worksheet;
        return (options.search === true || options.filters === true) && view.results ? view.results.length : rows.length;
    }

    updateResult() {
        return this.showResults(() => this.results);
    }

    /**
     * Show the rows of a search or a filter. When an error keeps the editor open, the rows from before stay.
     * @param getResults - Gives the positions of the rows, or null for all rows. It runs again after the save of the editor, which
     * can change what a search finds.
     * @param keep - Runs when an error keeps the editor open, after the rows from before are back.
     */
    private showResults(getResults: () => number[] | null, keep?: () => void) {
        const worksheet = this.worksheet;
        const old = { results: this.results, rows: [...worksheet.rows] };
        let results = getResults();
        this.results = results;
        let runs = 0;
        const before = worksheet.options.lazyLoading === true ? this.attachedRows() : null;

        let total = 0;
        // The rows that got their display, so that the second run keeps a display that a handler of the save sets
        const displays = new Map<HTMLElement, { old: string; now: string }>();
        // The first page of the results goes in the table. An open editor in a row that leaves detaches.
        this.showRows(
            () => {
                // A handler of the save can have started another search, or changed the rows of the results, which stay
                if (runs++ && this.results === results) {
                    results = getResults();
                    this.results = results;
                }
                this.pageNumber = 0;
                const { lazyLoading, pagination } = worksheet.options;
                total = lazyLoading === true ? 100 : pagination! > 0 ? pagination! : (worksheet.view.results ?? worksheet.rows).length;
                const shown = worksheet.view.results ? new Set(worksheet.view.results) : null;
                const wanted: HTMLTableRowElement[] = [];
                for (let j = 0; j < worksheet.rows.length; j++) {
                    const { element } = worksheet.rows[j];
                    const shows = !shown || shown.has(j);
                    if (shows && wanted.length < total) {
                        wanted.push(element);
                    }
                    const display = shows ? '' : 'none';
                    const last = displays.get(element);
                    if (last?.now !== display) {
                        displays.set(element, { old: last ? last.old : element.style.display, now: display });
                        element.style.display = display;
                    }
                }
                return wanted;
            },
            () => {
                // The tab stop of the grid can be in a row that is not in the results
                worksheet.selection.updateTabStop();

                // Update pagination
                if (worksheet.options.pagination! > 0) {
                    this.updatePagination();
                }

                worksheet.selection.updateCorner();

                worksheet.dispatch('onupdateresult', worksheet, worksheet.view.results);

                if (before) {
                    this.attached(before);
                }
            },
            () => {
                // A handler can have changed the rows or the results before its error
                if (this.results === results && isSame(worksheet.rows, old.rows)) {
                    this.results = old.results;
                    for (const [element, display] of displays) {
                        if (element.style.display === display.now) {
                            element.style.display = display.old;
                        }
                    }
                }
                keep?.();
            }
        );

        return total;
    }

    /**
     * Update order arrow
     */
    updateOrderArrow(column: number, order: boolean | number) {
        const worksheet = this.worksheet;

        // Remove order
        for (const header of worksheet.headers) {
            header.classList.remove('arrow-up');
            header.classList.remove('arrow-down');
        }

        // No order specified then toggle order. shiftColumns can have deleted the column of a sort in the history.
        if (order) {
            worksheet.headers[column]?.classList.add('arrow-up');
        } else {
            worksheet.headers[column]?.classList.add('arrow-down');
        }
    }

    /**
     * Update rows position
     */
    updateOrder(rows: number[]) {
        const worksheet = this.worksheet;

        // History
        const data: Worksheet['options']['data'] = [];
        for (let j = 0; j < rows.length; j++) {
            data[j] = worksheet.options.data[rows[j]];
        }
        worksheet.options.data = data;

        const records: Worksheet['records'] = [];
        for (let j = 0; j < rows.length; j++) {
            records[j] = worksheet.records[rows[j]];

            for (const cell of records[j]) {
                cell.y = j;
            }
        }
        worksheet.records = records;

        const rowObjects: Worksheet['rows'] = [];
        for (let j = 0; j < rows.length; j++) {
            rowObjects[j] = worksheet.rows[rows[j]];
            rowObjects[j].y = j;
        }
        worksheet.rows = rowObjects;
        worksheet.editor.sortRows(rows);

        // Update references. A frozen row that leaves the table can save an editor.
        const errors = new Errors();
        worksheet.formulas.updateTableReferences({}, errors);
        worksheet.history.readyMerges();
        errors.run(() => this.followEditor(() => this.showOrder(rows)));
        // The cells of a table without pages move without a new page
        errors.run(() => worksheet.editor.settle());
        errors.throwFirst();
    }

    /**
     * Show the rows of the results or of the first page after a sort.
     * @param rows - The old row of each row.
     */
    private showOrder(rows: number[]) {
        const worksheet = this.worksheet;

        // A handler of the save of an editor can load the worksheet again
        if (worksheet.view !== this) {
            return;
        }

        // Redo search
        if (this.results) {
            // The rows that show until then, at their new positions
            const shown = new Set(this.results);
            this.results = rows.flatMap((row, j) => (shown.has(row) ? [j] : []));
            // A filter after a search leaves the text of the search in its input
            if (this.filters.some((filter) => filter?.length)) {
                // When a delete removed all its rows, the filter still shows none
                this.applyFilter(undefined, !this.results.length);
            } else if (worksheet.searchInput.value) {
                worksheet.search(worksheet.searchInput.value);
            } else {
                // The application emptied the input of the search without a new search, so the same rows stay
                this.updateResult();
            }
        } else {
            // Create page
            if (worksheet.options.pagination! > 0) {
                worksheet.page(0);
            } else if (worksheet.options.lazyLoading === true) {
                this.loadPage(0);
            } else {
                this.placeRows(worksheet.rows.map(({ element }) => element));
                // A moved row loses the focus
                worksheet.selection.updateTabStop();
            }
        }
    }

    /**
     * Sort data and reload table
     */
    orderBy(column: number, order?: 0 | 1): boolean | undefined {
        const worksheet = this.worksheet;

        // The application sorts the rows of the row source mode
        if (worksheet.rowSource || !worksheet.headers[column]) {
            return false;
        }

        if (column >= 0) {
            let merges;
            // Merged cells
            if (worksheet.options.mergeCells && Object.keys(worksheet.options.mergeCells).length > 0) {
                if (!askConfirm(worksheet.parent.config, translate('This action will destroy any existing merged cells. Are you sure?'))) {
                    return false;
                } else {
                    // Remove merged cells. The selection of the user stays, and the undo merges them again.
                    merges = worksheet.merges.removeCrossed(Object.keys(worksheet.options.mergeCells));
                }
            }

            // Direction
            if (order == null) {
                order = worksheet.headers[column].classList.contains('arrow-down') ? 1 : 0;
            } else {
                order = order ? 1 : 0;
            }

            // Test order
            // The row and the value to sort by
            let temp: jspreadsheet.SortingItem[] = [];
            if (
                worksheet.options.columns?.[column] &&
                ((worksheet.options.columns[column].type as string) === 'number' ||
                    worksheet.options.columns[column].type === 'numeric' ||
                    (worksheet.options.columns[column].type as string) === 'percentage' ||
                    (worksheet.options.columns[column].type as string) === 'autonumber' ||
                    worksheet.options.columns[column].type === 'color')
            ) {
                for (let j = 0; j < worksheet.options.data.length; j++) {
                    temp[j] = [j, Number(worksheet.options.data[j][column])];
                }
            } else if (
                worksheet.options.columns?.[column] &&
                (worksheet.options.columns[column].type === 'calendar' ||
                    worksheet.options.columns[column].type === 'checkbox' ||
                    worksheet.options.columns[column].type === 'radio')
            ) {
                for (let j = 0; j < worksheet.options.data.length; j++) {
                    temp[j] = [j, worksheet.options.data[j][column]];
                }
            } else {
                for (let j = 0; j < worksheet.options.data.length; j++) {
                    const { element } = worksheet.records[j][column];
                    // An open editor does not change the order
                    const text = worksheet.editor.cell === element ? worksheet.editor.getCellText() : element.textContent;
                    temp[j] = [j, text.toLowerCase()];
                }
            }

            // Default sorting method
            if (typeof worksheet.parent.config.sorting !== 'function') {
                worksheet.parent.config.sorting = (direction) => {
                    return (a, b) => {
                        const valueA = a[1];
                        const valueB = b[1];

                        if (!direction) {
                            return valueA === '' && valueB !== '' ? 1 : valueA !== '' && valueB === '' ? -1 : valueA > valueB ? 1 : valueA < valueB ? -1 : 0;
                        } else {
                            return valueA === '' && valueB !== '' ? 1 : valueA !== '' && valueB === '' ? -1 : valueA > valueB ? -1 : valueA < valueB ? 1 : 0;
                        }
                    };
                };
            }

            const { sorting } = worksheet.parent.config;
            const direction = order;
            temp = worksheet.rowManager.leave(() => temp.sort(sorting(direction)));

            // Save history
            const newValue = [];
            for (let j = 0; j < temp.length; j++) {
                newValue[j] = temp[j][0];
            }

            // Save history
            worksheet.history.add({
                action: 'orderBy',
                rows: newValue,
                column,
                order,
                ...(merges && { merges }),
            });

            // Update order
            this.updateOrderArrow(column, order);
            this.updateOrder(newValue);

            // On sort event
            worksheet.dispatch(
                'onsort',
                worksheet,
                column,
                order,
                newValue.map((row) => row)
            );

            return true;
        }
    }

    /**
     * The number of frozen rows that lazy loading keeps first in the table body. With the results of a search or the
     * filters, the body holds only the results, so it keeps no frozen row.
     */
    private frozenRows() {
        return this.showsResults() ? 0 : this.worksheet.rowManager.getFreezeCount();
    }

    /**
     * True when the table body holds the results of a search or the filters.
     */
    private showsResults() {
        const worksheet = this.worksheet;
        return (worksheet.options.search === true || worksheet.options.filters === true) && !!worksheet.view.results;
    }

    /**
     * Put the frozen rows first in the table body, and the other attached rows after them in their order. Lazy loading
     * needs this after an insert, a move or a delete in the frozen rows.
     * @param left - The rows that were frozen before the change and are not frozen now.
     */
    attachFrozen(left: HTMLTableRowElement[] = []) {
        const worksheet = this.worksheet;
        const frozen = this.frozenRows();
        // The rows of the results have gaps in data-y, so the runs below do not apply to them. When the last frozen
        // rows leave, they leave the table as the other rows do.
        if (worksheet.options.lazyLoading !== true || this.showsResults() || (!frozen && !left.length)) {
            return;
        }
        const before = this.attachedRows();
        const errors = new Errors();

        const tbody = worksheet.tbody;
        function y(row: Element) {
            return parseInt(row.getAttribute('data-y'));
        }
        const others = Array.from(tbody.children)
            .filter((row) => y(row) >= frozen)
            .sort((a, b) => y(a) - y(b));

        // The runs of consecutive rows after the frozen rows
        const runs: Element[][] = [];
        for (const row of others) {
            const run = runs[runs.length - 1];
            if (run && y(row) === y(run[run.length - 1]) + 1) {
                run.push(row);
            } else {
                runs.push([row]);
            }
        }

        // A run that holds a row that left the frozen rows, with the rows inserted before it, is not next to the rows that
        // scroll, so it leaves the table. Without such a run, the longest run stays.
        let keep = runs;
        if (runs.length > 1) {
            const scrolled = runs.filter((run) => !run.some((row) => left.includes(row as HTMLTableRowElement)));
            keep = scrolled.length ? scrolled : runs;
            if (keep.length > 1) {
                keep = [keep.reduce((longest, run) => (run.length > longest.length ? run : longest))];
            }
        }
        for (const run of runs) {
            if (!keep.includes(run)) {
                for (const row of run) {
                    errors.run(() => this.removeRow(row));
                }
            }
        }

        const wanted = [...worksheet.rows.slice(0, frozen).map((row) => row.element), ...keep.flat()];
        for (let k = 0; k < wanted.length; k++) {
            if (tbody.children[k] !== wanted[k]) {
                tbody.insertBefore(wanted[k], tbody.children[k] || null);
            }
        }

        errors.run(() => worksheet.merges.place());

        errors.run(() => this.attached(before));
        errors.throwFirst();
    }

    /**
     * The first row of the table body that lazy loading can remove or insert before: the row after the frozen rows.
     */
    firstScrollRow() {
        const tbody = this.worksheet.tbody;
        return (tbody.children[this.frozenRows()] || tbody.lastChild) as HTMLTableRowElement;
    }

    /**
     * The row elements at some positions of the results of the search or the filter, or of all rows.
     */
    private getShownRows(start: number, end: number) {
        const { options, rows, view } = this.worksheet;
        const results = (options.search === true || options.filters === true) && view.results;
        // A slice counts a negative number from the end
        const range = [Math.max(start, 0), Math.max(end, 0)] as const;
        return (results ? results.slice(...range).map((j) => rows[j]) : rows.slice(...range)).map(({ element }) => element);
    }

    /**
     * Put rows in the table body, in their order, and remove the other rows. The rows that stay are not removed first, so an
     * open editor in such a row stays open. An editor in a row that leaves detaches.
     * @param getWanted - Gives the rows. It runs again after the save of the editor, which can add and remove rows.
     * @param finish - The rest of the change of the view. When a handler of the save throws an error, but the editor closed, the
     * error goes on after this, so that the rows and the page number fit together.
     * @param keep - Takes back what getWanted changed, when an error keeps the editor open.
     */
    private showRows(getWanted: () => HTMLTableRowElement[], finish: () => void, keep?: () => void) {
        const { worksheet } = this;
        const { editor, merges, tbody } = worksheet;
        const errors = new Errors();
        const oldPage = this.pageNumber;
        let wanted = getWanted();
        // A handler of the save can open another editor. The limit is for a handler that always opens one.
        for (let k = 0; k < 10 && editor.isOpen(); k++) {
            const row = editor.cell.parentNode as HTMLTableRowElement | null;
            if (row?.parentNode !== tbody || wanted.includes(row)) {
                break;
            }
            const { cell, opens } = editor;
            const newPage = this.pageNumber;
            const { shows } = this;
            try {
                editor.detach();
            } catch (error) {
                // The error keeps the editor open, so its page stays too, unless a handler has shown another page already
                if (editor.isKept(cell, opens)) {
                    keep?.();
                    if (this.shows === shows && row.parentNode === tbody && this.pageNumber === newPage && oldPage < this.countPages()) {
                        this.pageNumber = oldPage;
                    }
                    errors.keep(error);
                    errors.throwFirst();
                }
                errors.keep(error);
            }
            // A handler can load the worksheet again, which then has another view
            if (worksheet.view !== this) {
                errors.throwFirst();
                return;
            }
            wanted = getWanted();
            // The editor closes already, and its save called this
            if (editor.cell === cell) {
                break;
            }
        }
        const stay = new Set<Element>(wanted);
        for (const row of Array.from(tbody.children)) {
            if (!stay.has(row)) {
                errors.run(() => this.removeRow(row));
            }
        }
        this.placeRows(wanted);
        this.shows++;
        errors.run(() => merges.place());
        // An editor that was open in a row outside the body, for example after a move, detaches too
        errors.run(() => editor.settle());
        errors.run(finish);
        errors.throwFirst();
    }

    /** Put rows in the table body, in their order, and remove the other rows. The rows that stay in their order do not move. */
    private placeRows(rows: Element[]) {
        const { editor, tbody } = this.worksheet;
        const stay = new Set(rows);
        for (const row of Array.from(tbody.children)) {
            if (!stay.has(row)) {
                row.remove();
            }
        }
        // A cursor on the next row of the body, because the list of the children changes after each insert. The row of an editor
        // that has the focus does not move, because it would lose the focus: the other rows go before it and after it.
        const anchor = rows.find((row) => row.parentNode === tbody && editor.hasFocusIn(row));
        let next = tbody.firstChild;
        for (const row of rows) {
            if (row === next || row === anchor) {
                next = row.nextSibling;
            } else {
                tbody.insertBefore(row, next);
            }
        }
    }

    /**
     * Remove a row from the table. If the row holds the open editor, detach the editor first: oneditordetach can take the
     * edit, else the editor saves. The row also leaves when a handler throws an error.
     */
    removeRow(row: ChildNode) {
        const worksheet = this.worksheet;

        try {
            if (worksheet.editor.isOpen() && row.contains(worksheet.editor.cell)) {
                worksheet.editor.detach();
            }
        } finally {
            // The save can show the page again, without the row
            if (row.parentNode === worksheet.tbody) {
                worksheet.tbody.removeChild(row);
            }
        }
    }

    /**
     * Remove a row during a load of the lazy loading.
     * @param errors - Keeps an error of a handler.
     * @returns False when a handler of the save of the editor changed the rows, the results or the rows in the table body.
     * Then the row stays, and the load ends, because its positions are old.
     */
    private removeLoaded(row: ChildNode, errors: Errors) {
        const { editor, tbody } = this.worksheet;
        if (editor.isOpen() && row.contains(editor.cell)) {
            const results = this.getResults();
            const before = [[...results], [...this.worksheet.rows], [...tbody.children]];
            errors.run(() => editor.detach());
            const after = [this.getResults(), this.worksheet.rows, [...tbody.children]];
            if (!after.every((list, k) => isSame(list, before[k]))) {
                return false;
            }
        }
        row.remove();
        return true;
    }

    /**
     * The rows in the table body, before a load of the lazy loading.
     */
    private attachedRows() {
        return new Set<Element>(this.worksheet.tbody.children);
    }

    /**
     * Tell the application the rows that a load of the lazy loading put in the table body, and that were not in it before
     * the load, as [from, to] pairs of row indexes, with onrowsattached.
     * @param before - The rows in the table body before the load.
     */
    private attached(before: Set<Element>) {
        const worksheet = this.worksheet;
        const indexes = Array.from(worksheet.tbody.children)
            .filter((row) => !before.has(row))
            .map((row) => parseInt(row.getAttribute('data-y')!))
            .sort((a, b) => a - b);
        const ranges: [number, number][] = [];
        for (const y of indexes) {
            const last = ranges[ranges.length - 1];
            if (last && last[1] + 1 >= y) {
                last[1] = Math.max(last[1], y);
            } else {
                ranges.push([y, y]);
            }
        }
        if (ranges.length) {
            worksheet.dispatch('onrowsattached', worksheet, ranges);
        }
    }

    /**
     * Start the next scroll check of the lazy loading from the current scroll position, without the direction of an
     * earlier wheel event. The application calls it after it sets the scroll position.
     */
    resetLazyScroll() {
        this.lazyScrollTop = this.worksheet.content.scrollTop;
        this.lazyWheel = 0;
    }

    /**
     * Fill the table body with the frozen rows and the rows from 10 rows above a row, up to a page of 100 rows, or with
     * the last rows. With a search or the filters, the rows are rows of the results, from the first result at or after the
     * row. The scroll position does not change. Without lazy loading, nothing occurs.
     * @param y - Index of the row.
     */
    loadRow(y: number) {
        this.loadFrom(y, 10);
    }

    /**
     * After a delete of rows that the table body held, fill the body again from the first row in it that stays, or from
     * the row after the deleted rows. So the body holds a page of rows again, and the rows in view stay. Without lazy
     * loading, nothing occurs.
     * @param y - Index of the first row after the deleted rows.
     */
    fillAfterDelete(y: number) {
        const frozen = this.frozenRows();
        for (const row of Array.from(this.worksheet.tbody.children)) {
            const index = parseInt(row.getAttribute('data-y')!);
            if (index >= frozen) {
                this.loadFrom(index, 0);
                return;
            }
        }
        this.loadFrom(y, 0);
    }

    /**
     * Fill the table body with the frozen rows and a page of rows from some rows above a row, or with the last rows.
     * @param y - Index of the row.
     * @param above - The number of rows above the row.
     */
    private loadFrom(y: number, above: number) {
        const worksheet = this.worksheet;
        if (worksheet.options.lazyLoading !== true || typeof y !== 'number' || !Number.isFinite(y)) {
            return;
        }
        const before = this.attachedRows();

        const quantityPerPage = 100;
        this.showRows(
            () => {
                const results =
                    (worksheet.options.search === true || worksheet.options.filters === true) && worksheet.view.results ? worksheet.view.results : null;
                const total = results ? results.length : worksheet.rows.length;
                const frozen = this.frozenRows();
                let position = Math.floor(y);
                if (results) {
                    position = results.findIndex((row) => row >= position);
                    if (position < 0) {
                        position = total;
                    }
                }
                const start = Math.max(frozen, Math.min(position - above, total - (quantityPerPage - frozen)));
                const end = Math.min(total, start + quantityPerPage - frozen);

                return [...worksheet.rows.slice(0, frozen).map(({ element }) => element), ...this.getShownRows(start, end)];
            },
            () => {
                // The tab stop of the grid can be in a removed row, and the selection corner can be in another place
                worksheet.selection.updateTabStop();
                worksheet.selection.updateCorner();

                this.attached(before);
            }
        );
    }

    /**
     * Change the zoom factor of the spreadsheet, and apply it to the built worksheets. The frozen columns and the
     * selection corner use the factor, so they are placed again.
     */
    setZoom(zoom: number) {
        const spreadsheet = this.worksheet.parent;
        const factor = Number(zoom);
        const next = Number.isFinite(factor) && factor > 0 ? factor : 1;
        for (const worksheet of spreadsheet.worksheets) {
            // A pop-up editor at a fixed place does not move with its cell, so it saves and closes, as after a scroll
            if (worksheet.editor?.isOpen() && worksheet.view.hasFloatingEditor(worksheet.editor.x)) {
                worksheet.editor.close(worksheet.editor.cell, true);
            }
        }
        const previous = spreadsheet.worksheets[0] ? zoomOf(spreadsheet.worksheets[0]) : 1;
        spreadsheet.config.zoom = next;
        for (const worksheet of spreadsheet.worksheets) {
            if (worksheet.zoomed) {
                applyZoom(worksheet);
                // The scroll position is in screen pixels, so the same cells stay in view
                worksheet.content.scrollLeft = (worksheet.content.scrollLeft * next) / previous;
                worksheet.content.scrollTop = (worksheet.content.scrollTop * next) / previous;
                worksheet.columns.updateFreezePosition();
                // The view holds another number of rows and columns
                if (worksheet.rowSource) {
                    worksheet.renderRows();
                }
                worksheet.selection.updateCorner();
            }
        }
    }

    /**
     * Go to a page in a lazyLoading
     */
    loadPage(pageNumber: number) {
        const worksheet = this.worksheet;
        const before = this.attachedRows();

        // Per page
        const quantityPerPage = 100;

        // The frozen rows stay first. Only the rows outside the new page leave, so an editor in a row of the new page
        // stays open. More than one page can be attached before, for example after an insert next to the attached rows.
        this.showRows(
            () => {
                const total = this.countResults();
                const page = pageNumber == null || pageNumber === -1 ? Math.ceil(total / quantityPerPage) - 1 : pageNumber;
                const finalRow = Math.min(page * quantityPerPage + quantityPerPage, total);
                const frozen = this.frozenRows();
                return [
                    ...worksheet.rows.slice(0, frozen).map(({ element }) => element),
                    // A page has 100 rows with the frozen rows
                    ...this.getShownRows(Math.max(finalRow - quantityPerPage, frozen, finalRow - (quantityPerPage - frozen)), finalRow),
                ];
            },
            () => {
                // The tab stop of the grid can be in a removed row
                worksheet.selection.updateTabStop();

                this.attached(before);
            }
        );
    }

    loadValidation() {
        const worksheet = this.worksheet;

        if (worksheet.selection.range) {
            let currentRow = parseInt(this.firstScrollRow().getAttribute('data-y'));
            let selectedRow = parseInt(worksheet.selection.range[3]);
            let total = worksheet.rows.length;

            // With search or filters, the pages are pages of the results
            if ((worksheet.options.search === true || worksheet.options.filters === true) && worksheet.view.results) {
                currentRow = worksheet.view.results.indexOf(currentRow);
                selectedRow = worksheet.view.results.indexOf(selectedRow);
                total = worksheet.view.results.length;

                if (selectedRow < 0) {
                    return false;
                }
            }

            const currentPage = currentRow / 100;
            const selectedPage = parseInt(selectedRow / 100);
            const totalPages = parseInt(total / 100);

            if (currentPage !== selectedPage && selectedPage <= totalPages) {
                if (worksheet.rows[worksheet.selection.range[3] as number].element.parentNode !== worksheet.tbody) {
                    this.loadPage(selectedPage);
                    return true;
                }
            }
        }

        return false;
    }

    /** The positions of the rows that a search or a filter shows, or all rows. */
    private getResults(): number[] | Worksheet['rows'] {
        const { options, rows } = this.worksheet;
        return ((options.search === true || options.filters === true) && this.results) || rows;
    }

    loadUp() {
        const worksheet = this.worksheet;
        const before = this.attachedRows();
        const errors = new Errors();

        // Search: the indexes of the rows found, or the rows
        const results = this.getResults();
        let test = 0;
        if (results.length > 100) {
            // Get the first element in the page, after the frozen rows
            const frozen = this.frozenRows();
            let item = parseInt(this.firstScrollRow().getAttribute('data-y'));
            if ((worksheet.options.search === true || worksheet.options.filters === true) && worksheet.view.results) {
                item = (results as number[]).indexOf(item);
            }
            if (item > frozen) {
                const anchor = anchorRow(worksheet.tbody, false, frozen);
                for (let j = 0; j < 30; j++) {
                    item = item - 1;
                    if (item >= frozen) {
                        if ((worksheet.options.search === true || worksheet.options.filters === true) && worksheet.view.results) {
                            worksheet.tbody.insertBefore(worksheet.rows[results[item] as number].element, this.firstScrollRow());
                        } else {
                            worksheet.tbody.insertBefore(worksheet.rows[item].element, this.firstScrollRow());
                        }
                        if (worksheet.tbody.children.length > 100) {
                            test = 1;
                            if (!this.removeLoaded(worksheet.tbody.lastChild!, errors)) {
                                break;
                            }
                        }
                    }
                }
                errors.run(() => worksheet.merges.place());
                this.keepAnchor(anchor);
            }
        }

        // The tab stop of the grid can be in a removed row
        worksheet.selection.updateTabStop();

        errors.run(() => this.attached(before));
        errors.throwFirst();

        return test;
    }

    loadDown() {
        const worksheet = this.worksheet;
        const before = this.attachedRows();
        const errors = new Errors();

        // Search: the indexes of the rows found, or the rows
        const results = this.getResults();
        let test = 0;
        if (results.length > 100) {
            // Get the last element in the page
            let item = parseInt((worksheet.tbody.lastChild as HTMLElement).getAttribute('data-y'));
            if ((worksheet.options.search === true || worksheet.options.filters === true) && worksheet.view.results) {
                item = (results as number[]).indexOf(item);
            }
            if (item < worksheet.rows.length - 1) {
                const anchor = anchorRow(worksheet.tbody, true, this.frozenRows());
                for (let j = 0; j <= 30; j++) {
                    if (item < results.length) {
                        if ((worksheet.options.search === true || worksheet.options.filters === true) && worksheet.view.results) {
                            worksheet.tbody.appendChild(worksheet.rows[results[item] as number].element);
                        } else {
                            worksheet.tbody.appendChild(worksheet.rows[item].element);
                        }
                        if (worksheet.tbody.children.length > 100) {
                            test = 1;
                            if (!this.removeLoaded(this.firstScrollRow(), errors)) {
                                break;
                            }
                        }
                    }
                    item = item + 1;
                }
                errors.run(() => worksheet.merges.place());
                this.keepAnchor(anchor);
            }
        }

        // The tab stop of the grid can be in a removed row
        worksheet.selection.updateTabStop();

        errors.run(() => this.attached(before));
        errors.throwFirst();

        return test;
    }

    /**
     * Move the view by the distance that the anchor row of a load moved, so the rows in the view stay in place. If the
     * load removed the anchor row, the view does not move.
     */
    private keepAnchor(anchor: ReturnType<typeof anchorRow>) {
        const content = this.worksheet.content;
        if (anchor && anchor.row.offsetParent !== null) {
            // offsetTop is in grid pixels, and the scroll position in screen pixels
            content.scrollTop = content.scrollTop + toScreen(this.worksheet, anchor.row.offsetTop - anchor.top);
        }
        // The browser can clamp the position, so the next check must see no scroll
        this.lazyScrollTop = content.scrollTop;
    }

    /**
     * Load more rows of the lazy loading when the content is scrolled near its top or its bottom. The rows load only in
     * the direction of the scroll, so a load at the bottom and a load at the top cannot alternate.
     */
    wheel(e?: WheelEvent) {
        const worksheet = this.worksheet;

        if (worksheet.options.lazyLoading === true) {
            if (e?.type === 'wheel' && e.deltaY) {
                this.lazyWheel = Math.sign(e.deltaY);
            }

            if (libraryBase.jspreadsheet.timeControlLoading == null) {
                libraryBase.jspreadsheet.timeControlLoading = setTimeout(() => {
                    // loadWorksheet can replace the table of the worksheet before the timer ends
                    if (worksheet.view !== this) {
                        libraryBase.jspreadsheet.timeControlLoading = null;
                        return;
                    }
                    const content = worksheet.content;
                    // The last wheel event, else the change of the scroll position since the last check or load
                    const direction = this.lazyWheel || Math.sign(content.scrollTop - this.lazyScrollTop);
                    this.lazyWheel = 0;
                    this.lazyScrollTop = content.scrollTop;

                    // True also after an error of a handler
                    let loads = true;
                    try {
                        if (direction > 0 && content.scrollTop + content.clientHeight >= content.scrollHeight - 10) {
                            loads = !!this.loadDown();
                        } else if (direction < 0 && content.scrollTop < 10) {
                            loads = !!this.loadUp();
                        } else {
                            loads = false;
                        }
                    } finally {
                        libraryBase.jspreadsheet.timeControlLoading = null;
                        if (loads) {
                            worksheet.selection.updateCorner();
                        }
                    }
                }, 100);
            }
        }
    }

    /**
     * The content of the worksheet scrolls: load more rows, place the frozen columns and close a floating editor.
     */
    scroll(e: Event) {
        const worksheet = this.worksheet;

        // The row source mode renders its window for the scroll position
        if (worksheet.rowSource) {
            worksheet.rowSource.render(false, true);
            worksheet.rowSource.columns?.render();
        } else {
            this.wheel();
        }

        const sideways = worksheet.content.scrollLeft !== worksheet.lastScrollLeft;
        worksheet.lastScrollLeft = worksheet.content.scrollLeft;
        worksheet.columns.placeScrolled();

        // The fill handle hides while its cell is under the header, the row numbers, or the frozen rows or columns
        if (sideways || worksheet.content.scrollTop !== this.lastScrollTop) {
            this.lastScrollTop = worksheet.content.scrollTop;
            worksheet.selection.updateCornerCover();
        }

        // Close a floating editor. The text editor is inside the cell and scrolls with it.
        if (worksheet.options.lazyLoading === true || worksheet.options.tableOverflow === true) {
            if (worksheet.editor.isOpen() && this.hasFloatingEditor(worksheet.editor.x) && (e.target as HTMLElement).className.substr(0, 9) !== 'jdropdown') {
                worksheet.editor.close(worksheet.editor.cell, true);
            }
        }
    }

    /**
     * Check if the editor of a column floats over the page. It does not move with the cell.
     */
    hasFloatingEditor(x: number) {
        const worksheet = this.worksheet;

        const column = worksheet.options.columns?.[x];
        if (!column?.type) {
            return false;
        }

        return typeof column.type === 'object' || ['dropdown', 'calendar', 'color', 'html', 'image'].includes(column.type);
    }
}
