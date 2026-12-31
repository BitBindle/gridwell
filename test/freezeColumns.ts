import { expect } from 'chai';

import jspreadsheet, { type Worksheet } from './support/jspreadsheet';

function rect(left: number, top: number, width: number, height: number) {
    // The rectangle has no toJSON, which the code does not call
    return () => ({ left, top, width, height, right: left + width, bottom: top + height, x: left, y: top }) as DOMRect;
}

function scrolledWorksheet(scrollLeft: number) {
    const data: string[][] = [];
    for (let j = 0; j < 5; j++) {
        data.push([]);
        for (let i = 0; i < 12; i++) {
            data[j].push(`${i}:${j}`);
        }
    }

    const worksheet = jspreadsheet(root, {
        worksheets: [{ data, freezeColumns: 2, defaultColWidth: 300, columns: [{ width: 100 }, { width: 100 }], tableOverflow: true }],
    })[0];

    // The worksheet is 600 pixels wide. The frozen columns are 200 pixels wide.
    Object.defineProperty(worksheet.content, 'scrollLeft', { value: scrollLeft, writable: true });
    worksheet.content.getBoundingClientRect = rect(0, 0, 600, 300);

    return worksheet;
}

describe('Freeze columns', () => {
    it('ArrowLeft puts the active cell to the right of the frozen columns, not under them', () => {
        const worksheet = scrolledWorksheet(900);

        // Column H starts at the left border of the content, under the row numbers and the frozen columns
        worksheet.records[1][7].element.getBoundingClientRect = rect(0, 30, 300, 25);

        worksheet.updateSelectionFromCoords(8, 1, 8, 1);
        worksheet.left();

        expect(worksheet.selection.range!.map(Number)).to.eql([7, 1, 7, 1]);
        // The row numbers are 50 pixels wide
        expect(worksheet.content.scrollLeft).to.equal(900 - 50 - 200 - 1);
    });

    it('keeps the scroll position when ArrowLeft selects a cell of a frozen column', () => {
        const worksheet = scrolledWorksheet(900);

        // The frozen column B stays at the left of the content, next to the row numbers and column A
        worksheet.records[1][1].element.getBoundingClientRect = rect(150, 30, 100, 25);

        worksheet.updateSelectionFromCoords(2, 1, 2, 1);
        worksheet.left();

        expect(worksheet.selection.range!.map(Number)).to.eql([1, 1, 1, 1]);
        expect(worksheet.content.scrollLeft).to.equal(900);
    });

    it('ArrowRight from a frozen column puts the active cell to the right of the frozen columns', () => {
        const worksheet = scrolledWorksheet(900);

        // Column C starts 251 pixels from the left of the table, so it is far to the left of the content
        worksheet.records[1][2].element.getBoundingClientRect = rect(251 - 900, 30, 300, 25);

        worksheet.updateSelectionFromCoords(1, 1, 1, 1);
        worksheet.right();

        expect(worksheet.selection.range!.map(Number)).to.eql([2, 1, 2, 1]);
        expect(worksheet.content.scrollLeft).to.equal(0);
    });

    it('keeps the scroll position when ArrowLeft selects column A at a small scroll and the index column is hidden', () => {
        const worksheet = scrolledWorksheet(40);
        worksheet.hideIndex();

        // The columns are frozen at each scroll, so column A stays at the left of the content
        worksheet.records[1][0].element.getBoundingClientRect = rect(0, 30, 100, 25);

        worksheet.updateSelectionFromCoords(1, 1, 1, 1);
        worksheet.left();

        expect(worksheet.selection.range!.map(Number)).to.eql([0, 1, 0, 1]);
        expect(worksheet.content.scrollLeft).to.equal(40);
    });
    it('places the frozen columns of each worksheet when two worksheets scroll to the same position', async () => {
        const data = [];
        for (let j = 0; j < 3; j++) {
            data.push(['a', 'b', 'c', 'd']);
        }
        const options = { data, freezeColumns: 1, tableOverflow: true };
        const worksheets = jspreadsheet(root, { worksheets: [options, { ...options }] });
        await new Promise((resolve) => setTimeout(resolve));

        for (const worksheet of worksheets) {
            Object.defineProperty(worksheet.content, 'scrollLeft', { value: 0, writable: true });
        }

        worksheets[0].content.scrollLeft = 200;
        worksheets[0].content.dispatchEvent(new window.Event('scroll'));
        worksheets[1].content.scrollLeft = 200;
        worksheets[1].content.dispatchEvent(new window.Event('scroll'));

        expect(worksheets[0].records[1][0].element.classList.contains('jss_freezed')).to.equal(true);
        expect(worksheets[1].records[1][0].element.classList.contains('jss_freezed')).to.equal(true);
    });
});

describe('Freeze columns with a hidden index column', () => {
    function scroll(worksheet: Worksheet, scrollLeft: number) {
        // The scroll handler compares scrollLeft with the value of the last scroll, so start each test at 0
        worksheet.content.scrollLeft = 0;
        worksheet.content.dispatchEvent(new window.Event('scroll'));
        worksheet.content.scrollLeft = scrollLeft;
        worksheet.content.dispatchEvent(new window.Event('scroll'));
    }

    it('puts the frozen cells at the left border of the content when hideIndex hides the index column', () => {
        const worksheet = scrolledWorksheet(0);
        worksheet.hideIndex();

        scroll(worksheet, 900);

        expect(worksheet.records[1][0].element.classList.contains('jss_freezed')).to.equal(true);
        expect(worksheet.records[1][0].element.style.left).to.equal('899px');
        expect(worksheet.records[1][1].element.style.left).to.equal('899px');
    });

    it('freezes the columns at a small scroll when hideIndex hides the index column', () => {
        const worksheet = scrolledWorksheet(0);
        worksheet.hideIndex();

        scroll(worksheet, 20);

        expect(worksheet.headers[0].classList.contains('jss_freezed')).to.equal(true);
        expect(worksheet.records[1][0].element.classList.contains('jss_freezed')).to.equal(true);
        expect(worksheet.records[1][0].element.style.left).to.equal('19px');
    });

    it('shows the line of the frozen pane on the last frozen column without a scroll', () => {
        const worksheet = scrolledWorksheet(0);
        const has = (element: HTMLElement, name: string) => element.classList.contains(name);

        expect(has(worksheet.records[1][1].element, 'jss_freezed_last')).to.equal(true);
        expect(has(worksheet.headers[1], 'jss_freezed_last')).to.equal(true);
        expect(has(worksheet.records[1][1].element, 'jss_freezed')).to.equal(false);
        expect(has(worksheet.records[1][0].element, 'jss_freezed_last')).to.equal(false);
        expect(worksheet.records[1][1].element.style.left).to.equal('');

        // After a scroll and a scroll back, the line stays and the column is not frozen
        scroll(worksheet, 900);
        expect(has(worksheet.records[1][1].element, 'jss_freezed')).to.equal(true);
        scroll(worksheet, 0);
        expect(has(worksheet.records[1][1].element, 'jss_freezed_last')).to.equal(true);
        expect(has(worksheet.records[1][1].element, 'jss_freezed')).to.equal(false);
    });

    it('moves the line without a scroll to the column before a hidden last frozen column, and removes it with setFreeze', () => {
        const worksheet = scrolledWorksheet(0);
        const has = (element: HTMLElement) => element.classList.contains('jss_freezed_last');

        worksheet.hideColumn(1);
        worksheet.columns.updateFreezePosition();
        expect([has(worksheet.records[1][0].element), has(worksheet.records[1][1].element)]).to.eql([true, false]);

        worksheet.setFreeze(undefined, 0);
        expect([has(worksheet.records[1][0].element), has(worksheet.headers[0])]).to.eql([false, false]);
    });

    it('puts the frozen columns to the right of the row numbers at each scroll (issue #291)', () => {
        const worksheet = scrolledWorksheet(0);
        const left = () =>
            [worksheet.headers[0], worksheet.headers[1], worksheet.records[1][0].element, worksheet.records[1][1].element].map((cell) => cell.style.left);

        // The row numbers do not scroll away, so the columns are frozen from the first pixel. The left border of the
        // table, 1 pixel, scrolls away.
        scroll(worksheet, 20);
        expect(worksheet.records[1][0].element.classList.contains('jss_freezed')).to.equal(true);
        expect(left()).to.eql(['50px', '150px', '19px', '19px']);

        scroll(worksheet, 900);
        expect(left()).to.eql(['50px', '150px', '899px', '899px']);

        scroll(worksheet, 0);
        expect(left()).to.eql(['', '', '', '']);
    });

    it('moves a frozen cell with the scroll when the cell to its left has a width style', () => {
        const worksheet = scrolledWorksheet(0);
        worksheet.setStyle('A2', 'width', '80px');

        scroll(worksheet, 900);

        expect(worksheet.records[1][0].element.style.width).to.equal('80px');
        expect(worksheet.records[1][1].element.style.left).to.equal('899px');
    });

    it('puts the frozen cells at the left border of the content when hideIndex is called after the scroll', () => {
        const worksheet = scrolledWorksheet(0);

        scroll(worksheet, 900);
        worksheet.hideIndex();

        expect([worksheet.headers[0].style.left, worksheet.headers[1].style.left]).to.eql(['0px', '100px']);
        expect(worksheet.records[1][0].element.style.left).to.equal('899px');
        expect(worksheet.records[1][1].element.style.left).to.equal('899px');
    });

    it('puts the frozen cells to the right of the index column when showIndex is called after the scroll', () => {
        const worksheet = scrolledWorksheet(0);
        worksheet.hideIndex();

        scroll(worksheet, 900);
        worksheet.showIndex();

        expect([worksheet.headers[0].style.left, worksheet.headers[1].style.left]).to.eql(['50px', '150px']);
        expect(worksheet.records[1][0].element.style.left).to.equal('899px');
        expect(worksheet.records[1][1].element.style.left).to.equal('899px');
    });

    it('keeps the columns frozen when showIndex is called at a small scroll', () => {
        const worksheet = scrolledWorksheet(0);
        worksheet.hideIndex();

        scroll(worksheet, 20);
        worksheet.showIndex();

        expect(worksheet.headers[0].classList.contains('jss_freezed')).to.equal(true);
        expect([worksheet.headers[0].style.left, worksheet.records[1][0].element.style.left]).to.eql(['50px', '19px']);
    });

    it('hides and shows the index column when the worksheet has fewer columns than freezeColumns', () => {
        const worksheet = scrolledWorksheet(0);
        worksheet.deleteColumn(0, 11);

        expect(() => worksheet.hideIndex()).to.not.throw();
        expect(() => worksheet.showIndex()).to.not.throw();

        // The frozen columns are placed only after a scroll
        scroll(worksheet, 900);
        expect(() => worksheet.hideIndex()).to.not.throw();
        expect(() => worksheet.showIndex()).to.not.throw();
    });
});

describe('The row numbers at the left edge of the content (issue #291)', () => {
    function create(scrollLeft: number, freezeColumns = 0) {
        const data = Array.from({ length: 3 }, () => Array.from({ length: 12 }, () => 'x'));
        const worksheet = jspreadsheet(root, { worksheets: [{ data, tableOverflow: true, freezeColumns }] })[0];
        Object.defineProperty(worksheet.content, 'scrollLeft', { value: scrollLeft, writable: true });
        worksheet.content.getBoundingClientRect = rect(0, 0, 600, 300);
        for (const row of worksheet.rows) {
            (row.element.firstElementChild as HTMLElement).getBoundingClientRect = rect(0, 30, 50, 25);
        }
        return worksheet;
    }

    /** Give the cells of row 1 their place on the screen for the scroll position. Each column is 100 pixels wide. */
    function place(worksheet: Worksheet, width = 100) {
        for (const [x, record] of worksheet.records[1].entries()) {
            record.element.getBoundingClientRect = rect(51 + x * width - worksheet.content.scrollLeft, 30, width, 25);
        }
    }

    it('scrolls a cell out from under the row numbers when the keys select it', () => {
        const worksheet = create(320);
        place(worksheet);

        // Column D starts at 31 pixels, under the row numbers
        worksheet.updateSelectionFromCoords(4, 1, 4, 1);
        worksheet.left();
        expect(worksheet.content.scrollLeft).to.equal(300);

        // A cell that shows does not scroll
        place(worksheet);
        worksheet.right();
        expect(worksheet.content.scrollLeft).to.equal(300);

        worksheet.first();
        expect(worksheet.content.scrollLeft).to.equal(0);
    });

    it('shows the left part of a selected cell that is wider than the space next to the row numbers', () => {
        const worksheet = create(0);
        place(worksheet, 580);

        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        worksheet.right();

        expect(worksheet.content.scrollLeft).to.equal(580);
    });

    it('hides the fill handle of a cell under the row numbers after a scroll to the right', () => {
        const worksheet = create(0);
        place(worksheet);
        worksheet.updateSelectionFromCoords(1, 1, 1, 1);
        expect(worksheet.corner.style.display).to.equal('');

        for (const [scrollLeft, display] of [
            [150, ''],
            [210, 'none'],
            [150, ''],
        ] as const) {
            worksheet.content.scrollLeft = scrollLeft;
            place(worksheet);
            worksheet.content.dispatchEvent(new window.Event('scroll'));
            expect(worksheet.corner.style.display).to.equal(display);
        }
    });

    it('hides the fill handle of a cell under the frozen columns next to the row numbers', () => {
        const worksheet = create(0, 1);
        place(worksheet);
        worksheet.updateSelectionFromCoords(2, 1, 2, 1);

        // Column C ends at 141 pixels, and the frozen column at 150 pixels
        worksheet.content.scrollLeft = 210;
        place(worksheet);
        worksheet.content.dispatchEvent(new window.Event('scroll'));
        expect(worksheet.corner.style.display).to.equal('none');

        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        expect(worksheet.corner.style.display).to.equal('');
    });

    it('shows the fill handle next to the row numbers when the page scrolls, because the frozen columns scroll away', () => {
        const worksheet = create(0, 1);
        // The page scrolls 210 pixels, and the row numbers stay at the left edge of the window
        worksheet.content.getBoundingClientRect = rect(-210, 0, 1300, 300);
        for (const [x, record] of worksheet.records[1].entries()) {
            record.element.getBoundingClientRect = rect(51 + x * 100 - 210, 30, 100, 25);
        }

        worksheet.updateSelectionFromCoords(2, 1, 2, 1);
        expect(worksheet.corner.style.display).to.equal('');
        worksheet.updateSelectionFromCoords(1, 1, 1, 1);
        expect(worksheet.corner.style.display).to.equal('none');
    });
});

describe('Freeze columns after the columns change (issue #24)', () => {
    const scroll = (worksheet: Worksheet, scrollLeft: number) => {
        worksheet.content.scrollLeft = scrollLeft;
        worksheet.content.dispatchEvent(new window.Event('scroll'));
    };

    const frozen = (worksheet: Worksheet) =>
        worksheet.headers.map((header, x) => [header.classList.contains('jss_freezed'), worksheet.records[1][x].element.classList.contains('jss_freezed')]);

    const create = () => {
        const worksheet = scrolledWorksheet(0);
        scroll(worksheet, 400);
        return worksheet;
    };

    it('freezes the first columns after insertColumn before a frozen column', () => {
        const worksheet = create();

        worksheet.insertColumn(1, 0, true);

        expect(frozen(worksheet).slice(0, 4)).to.eql([
            [true, true],
            [true, true],
            [false, false],
            [false, false],
        ]);

        scroll(worksheet, 0);

        expect(frozen(worksheet).flat()).to.not.include(true);
    });

    it('freezes the first columns after deleteColumn and moveColumn', () => {
        const worksheet = create();

        worksheet.deleteColumn(0);
        expect(frozen(worksheet).slice(0, 3)).to.eql([
            [true, true],
            [true, true],
            [false, false],
        ]);

        worksheet.moveColumn(0, 5);
        expect(frozen(worksheet).map(([header]) => header)).to.eql(frozen(worksheet).map((value, x) => x < 2));
    });

    it('freezes the first columns after an undo of insertColumn', () => {
        const worksheet = create();

        worksheet.insertColumn(1, 0, true);
        worksheet.undo();

        expect(frozen(worksheet).slice(0, 3)).to.eql([
            [true, true],
            [true, true],
            [false, false],
        ]);
    });
});

describe('Freeze columns with a large number', () => {
    it('gives the frozen width of the columns that exist when the option is larger', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: [['a', 'b']], freezeColumns: 1e9, columns: [{ width: 100 }, { width: 300 }] }],
        });

        expect(worksheet.columns.getFreezeWidth()).to.equal(400);
    });
});
