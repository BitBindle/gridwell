import { expect } from 'chai';

import jspreadsheet, { type Worksheet } from './support/jspreadsheet';

function rows(count: number) {
    const data: string[][] = [];
    for (let j = 0; j < count; j++) {
        data.push([`${j}`]);
    }
    return data;
}

describe('Lazy loading', () => {
    it('loads the page of the selected row when the keyboard moves from a row that is not attached', () => {
        const instance = jspreadsheet(root, {
            worksheets: [{ data: rows(300), lazyLoading: true, tableOverflow: true }],
        });

        const worksheet = instance[0];

        // Row 251 is not attached
        worksheet.updateSelectionFromCoords(0, 250, 0, 250);
        worksheet.down();

        expect(worksheet.selection.range!.map(Number)).to.eql([0, 251, 0, 251]);
        expect(worksheet.tbody.contains(worksheet.records[251][0].element)).to.equal(true);

        worksheet.updateSelectionFromCoords(0, 250, 0, 250);
        worksheet.up();

        expect(worksheet.selection.range!.map(Number)).to.eql([0, 249, 0, 249]);
        expect(worksheet.tbody.contains(worksheet.records[249][0].element)).to.equal(true);
    });

    it('moves up to the first attached row without an error', () => {
        const instance = jspreadsheet(root, {
            worksheets: [{ data: rows(300), lazyLoading: true, tableOverflow: true }],
        });

        const worksheet = instance[0];

        // A move near the last attached row attaches the next rows and removes the first rows
        worksheet.updateSelectionFromCoords(0, 80, 0, 80);
        worksheet.down();

        const first = parseInt((worksheet.tbody.firstChild as HTMLElement).getAttribute('data-y'));
        expect(first).to.be.above(0);

        worksheet.updateSelectionFromCoords(0, first + 1, 0, first + 1);
        worksheet.up();

        expect(worksheet.selection.range!.map(Number)).to.eql([0, first, 0, first]);
    });

    it('attaches only the rows of the page when more than 100 rows are attached', () => {
        const instance = jspreadsheet(root, {
            worksheets: [{ data: rows(300), lazyLoading: true, tableOverflow: true }],
        });

        const worksheet = instance[0];

        // The keyboard attaches the last page, and an insert on the last page attaches all the new rows
        worksheet.updateSelectionFromCoords(0, 298, 0, 298);
        worksheet.down();
        worksheet.insertRow(150);
        expect(worksheet.tbody.children.length).to.equal(250);

        // The keyboard attaches the first page
        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        worksheet.up();

        const attached = Array.from(worksheet.tbody.children).map((row) => Number(row.getAttribute('data-y')));
        expect(attached).to.eql(rows(100).map((row, y) => y));
    });

    it('attaches only the rows of the page after an insert in the middle of the attached rows', () => {
        const instance = jspreadsheet(root, {
            worksheets: [{ data: rows(300), lazyLoading: true, tableOverflow: true }],
        });

        const worksheet = instance[0];

        // The first page is attached, and an insert next to an attached row attaches all the new rows
        worksheet.insertRow(150, 50);
        expect(worksheet.tbody.children.length).to.equal(250);

        // The keyboard attaches the last page
        worksheet.updateSelectionFromCoords(0, 448, 0, 448);
        worksheet.down();

        const attached = Array.from(worksheet.tbody.children).map((row) => Number(row.getAttribute('data-y')));
        expect(attached).to.eql(rows(100).map((row, y) => 350 + y));
    });

    it('loads the page of the selected result when the keyboard moves with a search', () => {
        const data: string[][] = [];
        for (let j = 0; j < 600; j++) {
            data.push([(j % 2 ? 'b' : 'a') + j]);
        }

        const instance = jspreadsheet(root, {
            worksheets: [{ data, search: true, lazyLoading: true, tableOverflow: true }],
        });

        const worksheet = instance[0];

        // The search keeps the even rows. Rows 302 and 452 are not attached.
        worksheet.search('a');

        worksheet.updateSelectionFromCoords(0, 300, 0, 300);
        worksheet.down();

        expect(worksheet.selection.range!.map(Number)).to.eql([0, 302, 0, 302]);
        expect(worksheet.tbody.contains(worksheet.records[302][0].element)).to.equal(true);

        worksheet.updateSelectionFromCoords(0, 450, 0, 450);
        worksheet.down();

        expect(worksheet.selection.range!.map(Number)).to.eql([0, 452, 0, 452]);
        expect(worksheet.tbody.contains(worksheet.records[452][0].element)).to.equal(true);
    });
});

describe('Scroll position after a lazy load', () => {
    const wait = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));
    const rowPrototype = window.HTMLTableRowElement.prototype as unknown as Record<string, unknown>;

    // jsdom has no layout. The stubs give each row that shows a height of 20 pixels, and the view a height of 400 pixels
    // or the height that build gets.
    // With shown false, each row has no offsetParent, as in a worksheet that does not show.
    let shown: boolean;
    let scrollTop: number;
    const isShown = (row: HTMLElement) => row.parentNode != null && row.style.display !== 'none';

    beforeEach(() => {
        shown = true;
        scrollTop = 0;
        Object.defineProperty(rowPrototype, 'offsetParent', {
            configurable: true,
            get(this: HTMLElement) {
                return shown && isShown(this) ? this.parentNode!.parentNode : null;
            },
        });
        Object.defineProperty(rowPrototype, 'offsetTop', {
            configurable: true,
            get(this: HTMLElement) {
                if (!isShown(this)) {
                    return 0;
                }
                const siblings = Array.from(this.parentNode!.children) as HTMLElement[];
                return siblings.slice(0, siblings.indexOf(this)).filter(isShown).length * 20;
            },
        });
    });

    afterEach(() => {
        delete rowPrototype.offsetParent;
        delete rowPrototype.offsetTop;
    });

    async function build(viewHeight = 400) {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: rows(300), lazyLoading: true, tableOverflow: true }] })[0];
        const content = worksheet.content;
        const scrollHeight = () => (Array.from(worksheet.tbody.children) as HTMLElement[]).filter(isShown).length * 20;
        Object.defineProperty(content, 'clientHeight', { get: () => viewHeight });
        Object.defineProperty(content, 'scrollHeight', { get: scrollHeight });
        Object.defineProperty(content, 'scrollTop', {
            get: () => scrollTop,
            set: (value: number) => {
                scrollTop = Math.max(0, Math.min(value, scrollHeight() - viewHeight));
            },
        });
        // The earlier tests can leave a timer of the lazy loading. The worksheet ignores a scroll until that timer ends.
        await wait(150);
        return worksheet;
    }

    async function wheel(worksheet: Worksheet, deltaY: number) {
        worksheet.content.dispatchEvent(new window.WheelEvent('wheel', { deltaY }));
        await wait(150);
    }

    function toBottom(worksheet: Worksheet) {
        worksheet.content.scrollTop = worksheet.content.scrollHeight;
    }

    const first = (worksheet: Worksheet) => Number((worksheet.tbody.firstChild as HTMLElement).getAttribute('data-y'));

    it('turns off the scroll anchoring of the browser, which would correct the scroll position a second time', async () => {
        const worksheet = await build();

        expect(worksheet.content.style.getPropertyValue('overflow-anchor')).to.equal('none');
    });

    it('keeps the last attached row in its place in the view after a load at the bottom', async () => {
        const worksheet = await build();
        toBottom(worksheet);
        const anchor = worksheet.tbody.lastChild as HTMLTableRowElement;
        const place = anchor.offsetTop - scrollTop;

        await wheel(worksheet, 100);

        expect(first(worksheet)).to.equal(30);
        expect(worksheet.tbody.contains(anchor)).to.equal(true);
        expect(anchor.offsetTop - scrollTop).to.equal(place);
        expect(scrollTop).to.equal(1000);
    });

    it('keeps the last row that shows in its place when the last attached row is hidden', async () => {
        const worksheet = await build();
        (worksheet.tbody.lastChild as HTMLElement).style.display = 'none';
        toBottom(worksheet);
        const anchor = (worksheet.tbody.lastChild as HTMLElement).previousSibling as HTMLTableRowElement;
        const place = anchor.offsetTop - scrollTop;

        await wheel(worksheet, 100);

        expect(first(worksheet)).to.equal(30);
        expect(anchor.offsetTop - scrollTop).to.equal(place);
    });

    it('keeps the first attached row in its place in the view after a load at the top', async () => {
        const worksheet = await build();
        toBottom(worksheet);
        await wheel(worksheet, 100);
        worksheet.content.scrollTop = 0;
        const anchor = worksheet.tbody.firstChild as HTMLTableRowElement;

        await wheel(worksheet, -100);

        expect(first(worksheet)).to.equal(0);
        expect(anchor.offsetTop - scrollTop).to.equal(0);
        expect(scrollTop).to.equal(600);
    });

    it('loads no rows at the top while a view higher than 30 rows scrolls down', async () => {
        const worksheet = await build(1000);
        const firsts = [];
        for (let k = 0; k < 8; k++) {
            // The wheel scrolls the content, as in a browser
            worksheet.content.scrollTop += 200;
            await wheel(worksheet, 200);
            firsts.push(first(worksheet));
        }

        expect(firsts).to.eql([0, 0, 0, 0, 30, 30, 30, 60]);
    });

    it('keeps the scroll position when no attached row shows', async () => {
        const worksheet = await build();
        toBottom(worksheet);
        shown = false;

        await wheel(worksheet, 100);

        expect(first(worksheet)).to.equal(30);
        expect(scrollTop).to.equal(1600);
    });

    it('loads nothing for a scroll event without a change of the scroll position', async () => {
        const worksheet = await build();
        toBottom(worksheet);
        await wheel(worksheet, 100);

        worksheet.content.dispatchEvent(new window.Event('scroll'));
        await wait(150);

        expect(first(worksheet)).to.equal(30);
    });

    it('loads no rows after the application sets the scroll position and calls resetLazyScroll', async () => {
        const worksheet = await build();

        toBottom(worksheet);
        worksheet.resetLazyScroll();
        worksheet.content.dispatchEvent(new window.Event('scroll'));
        await wait(150);

        expect(first(worksheet)).to.equal(0);
        expect(scrollTop).to.equal(1600);
    });

    it('loads rows after a scroll check without resetLazyScroll', async () => {
        const worksheet = await build();

        toBottom(worksheet);
        worksheet.content.dispatchEvent(new window.Event('scroll'));
        await wait(150);

        expect(first(worksheet)).to.equal(30);
    });

    it('ignores the direction of a wheel event before resetLazyScroll', async () => {
        const worksheet = await build();

        toBottom(worksheet);
        worksheet.content.dispatchEvent(new window.WheelEvent('wheel', { deltaY: 100 }));
        worksheet.resetLazyScroll();
        await wait(150);

        expect(first(worksheet)).to.equal(0);
    });

    it('loads rows for a scroll of the user after resetLazyScroll', async () => {
        const worksheet = await build();
        worksheet.content.scrollTop = 1000;
        worksheet.resetLazyScroll();

        toBottom(worksheet);
        await wheel(worksheet, 100);

        expect(first(worksheet)).to.equal(30);
    });

    it('loads nothing at the top for a scroll down near the top', async () => {
        const worksheet = await build();
        toBottom(worksheet);
        await wheel(worksheet, 100);
        worksheet.content.scrollTop = 5;

        await wheel(worksheet, 100);

        expect(first(worksheet)).to.equal(30);
        expect(scrollTop).to.equal(5);
    });
});

describe('Row changes of rows that lazy loading did not attach (#188, #189)', () => {
    const confirm = globalThis.confirm;

    beforeEach(() => {
        globalThis.confirm = () => true;
    });

    afterEach(() => {
        globalThis.confirm = confirm;
    });

    function create(options: Record<string, unknown> = {}) {
        return jspreadsheet(root, {
            worksheets: [{ data: rows(300), lazyLoading: true, tableOverflow: true, ...options }],
        })[0];
    }

    function attached(worksheet: Worksheet) {
        return Array.from(worksheet.tbody.children).map((tr) => Number(tr.getAttribute('data-y')));
    }

    it('attaches the rows that the undo of a delete brings back', () => {
        const worksheet = create();

        worksheet.deleteRow(95, 5);
        worksheet.undo();

        // The delete fills the body with 100 rows again, and the undo adds the 5 rows next to them
        expect(attached(worksheet)).to.eql(Array.from({ length: 105 }, (value, k) => k));
    });

    it('attaches the next rows after the redo of a delete, and loads rows on the next scroll without an error', async () => {
        const worksheet = create();

        worksheet.deleteRow(0, 100);
        worksheet.undo();
        // The table body holds only the rows that the redo deletes
        worksheet.view.loadPage(0);
        worksheet.redo();
        expect(attached(worksheet)).to.eql(Array.from({ length: 100 }, (value, k) => k));
        expect(worksheet.tbody.children[0].children[1].textContent).to.equal('100');

        worksheet.content.dispatchEvent(new Event('scroll'));
        await new Promise((resolve) => setTimeout(resolve, 150));
        expect(attached(worksheet)).to.have.length(100);
    });

    it('attaches the next results in place of deleted rows with a filter', () => {
        const worksheet = create({ filters: true });
        worksheet.view.filters[0] = Array.from({ length: 150 }, (value, k) => `${k * 2}`);
        worksheet.view.closeFilter(0);

        worksheet.deleteRow(0, 20);
        const ys = attached(worksheet);
        expect(ys).to.have.length(100);
        expect(ys).to.eql(worksheet.view.results!.slice(0, 100));
        expect(worksheet.tbody.children[0].children[1].textContent).to.equal('20');
    });

    it('undoes and redoes an insert of rows that are not attached (#188)', () => {
        const worksheet = create();

        worksheet.insertRow(5, 250);
        worksheet.undo();
        expect(worksheet.options.data.length).to.equal(300);
        expect(attached(worksheet)).to.eql(Array.from({ length: 100 }, (value, k) => k));

        worksheet.redo();
        expect(worksheet.options.data.length).to.equal(305);
        worksheet.undo();
        expect(worksheet.getColumnData(0)).to.eql(rows(300).map((row) => row[0]));
    });

    it('undoes a delete of rows that are not attached, and keeps them out of the table body', () => {
        const worksheet = create();

        worksheet.deleteRow(200, 3);
        worksheet.undo();

        expect(worksheet.getValueFromCoords(0, 200)).to.equal('200');
        expect(attached(worksheet)).to.eql(Array.from({ length: 100 }, (value, k) => k));
    });

    it('moves rows into and out of the attached rows, also on undo', () => {
        const worksheet = create();

        worksheet.moveRow(250, 260);
        worksheet.moveRow(250, 3);
        expect(worksheet.tbody.children[3]).to.equal(worksheet.rows[3].element);
        worksheet.moveRow(3, 250);
        expect(attached(worksheet)).to.eql(Array.from({ length: 100 }, (value, k) => k));

        worksheet.undo();
        worksheet.undo();
        worksheet.undo();
        expect(worksheet.getColumnData(0)).to.eql(rows(300).map((row) => row[0]));
    });

    it('moves a row with filters, and keeps the rows that the filter shows (#189)', () => {
        const worksheet = create({ filters: true });
        worksheet.view.filters[0] = Array.from({ length: 150 }, (value, k) => `${k * 2}`);
        worksheet.view.closeFilter(0);
        worksheet.updateSelectionFromCoords(0, 250, 0, 250);
        worksheet.down();

        worksheet.moveRow(4, 0);

        expect(worksheet.getValueFromCoords(0, 0)).to.equal('4');
        expect(worksheet.view.results!.slice(0, 4)).to.eql([0, 1, 3, 6]);
        // The attached rows are the rows of the filter after row 250, so the moved row is not attached
        const ys = attached(worksheet);
        expect(worksheet.tbody.contains(worksheet.rows[0].element)).to.equal(false);
        expect(ys.every((y) => worksheet.view.results!.includes(y))).to.equal(true);
        expect(ys).to.eql([...ys].sort((a, b) => a - b));

        // Back to the first rows: the moved row shows first
        worksheet.view.loadPage(0);
        expect(worksheet.tbody.children[0].children[1].textContent).to.equal('4');
    });

    it('attaches the rows of an insert after the last attached row, and the redo attaches the same rows (#238)', () => {
        const worksheet = create();

        worksheet.insertRow(2, 99);
        const inserted = attached(worksheet);
        expect(inserted).to.eql(Array.from({ length: 102 }, (value, k) => k));

        worksheet.undo();
        expect(attached(worksheet)).to.eql(Array.from({ length: 100 }, (value, k) => k));

        worksheet.redo();
        expect(attached(worksheet)).to.eql(inserted);
    });

    it('keeps the rows of an insert out of the table body when no row next to them is attached', () => {
        const worksheet = create();

        worksheet.insertRow(2, 150);
        expect(attached(worksheet)).to.eql(Array.from({ length: 100 }, (value, k) => k));

        worksheet.undo();
        worksheet.redo();
        expect(attached(worksheet)).to.eql(Array.from({ length: 100 }, (value, k) => k));
    });

    it('fills the table body again after a delete of attached rows, from the first row that stays', () => {
        const worksheet = create();
        const added: [number, number][][] = [];
        worksheet.parent.config.onrowsattached = (instance, ranges) => {
            added.push(ranges);
        };

        worksheet.deleteRow(10, 20);

        expect(attached(worksheet)).to.eql(Array.from({ length: 100 }, (value, k) => k));
        expect(worksheet.getValueFromCoords(0, 10)).to.equal('30');
        expect(added).to.eql([[[80, 99]]]);
    });

    it('fills the table body again after shiftRows deletes all attached rows', () => {
        const worksheet = create();

        worksheet.shiftRows(0, 150, false);

        expect(attached(worksheet)).to.eql(Array.from({ length: 100 }, (value, k) => k));
        expect(worksheet.getValueFromCoords(0, 0)).to.equal('150');
    });

    it('keeps the last page of rows after a delete at the end', () => {
        const worksheet = create();
        worksheet.loadRow(290);

        worksheet.deleteRow(250, 50);

        expect(attached(worksheet)).to.eql(Array.from({ length: 100 }, (value, k) => k + 150));
    });

    it('changes no attached row for a delete of rows that are not attached', () => {
        const worksheet = create();
        const added: [number, number][][] = [];
        worksheet.parent.config.onrowsattached = (instance, ranges) => {
            added.push(ranges);
        };

        worksheet.deleteRow(200, 10);

        expect(attached(worksheet)).to.eql(Array.from({ length: 100 }, (value, k) => k));
        expect(added).to.eql([]);
    });
});
