import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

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

describe('The cells around the rows of the frozen columns (issue #294)', () => {
    type Options = Partial<Jspreadsheet.WorksheetOptions>;

    /** Ten columns, 100 pixels wide, with the first two frozen. */
    function create(options: Options, scrollLeft = 0) {
        const data = Array.from({ length: 5 }, (_, y) => Array.from({ length: 10 }, (_, x) => `${x}:${y}`));
        const worksheet = jspreadsheet(root, { worksheets: [{ data, tableOverflow: true, freezeColumns: 2, ...options }] })[0];
        scroll(worksheet, scrollLeft);
        return worksheet;
    }
    function scroll(worksheet: Worksheet, scrollLeft: number) {
        Object.defineProperty(worksheet.content, 'scrollLeft', { value: scrollLeft, writable: true, configurable: true });
        worksheet.content.dispatchEvent(new window.Event('scroll'));
    }
    const lefts = (row: Element) => Array.from(row.children, (cell) => (cell as HTMLElement).style.left).slice(1, 4);
    const nested = (worksheet: Worksheet) => Array.from(worksheet.thead.children[0].children).slice(1) as HTMLTableCellElement[];

    it('places the filters and the footers as the headers', () => {
        const worksheet = create({ filters: true, footers: [['a', 'b', 'c'], ['d']] }, 250);
        const rows = [worksheet.headerContainer, worksheet.filter!, ...worksheet.tfoot!.children];
        for (const row of rows) {
            expect(lefts(row)).to.eql(['50px', '150px', '']);
            expect(Array.from(row.children, (cell) => cell.classList.contains('jss_freezed')).slice(1, 4)).to.eql([true, true, false]);
            expect(row.children[2].classList.contains('jss_freezed_last')).to.equal(true);
        }

        worksheet.setFreeze(undefined, 1);
        for (const row of rows) {
            expect(lefts(row)).to.eql(['50px', '', '']);
            expect(row.children[2].classList.contains('jss_freezed_last')).to.equal(false);
        }

        scroll(worksheet, 0);
        for (const row of rows) {
            expect(lefts(row)).to.eql(['', '', '']);
        }
    });

    it('places the footers that setFooter adds after a scroll', () => {
        const worksheet = create({}, 250);

        worksheet.formulas.setFooter([['a', 'b', 'c']]);

        expect(lefts(worksheet.tfoot!.children[0])).to.eql(['50px', '150px', '']);
    });

    it('shows a nested header over its frozen columns and over its other columns that did not scroll away', () => {
        const worksheet = create({
            nestedHeaders: [
                [
                    { title: 'One', colspan: 1 },
                    { title: 'Four', colspan: 4 },
                    { title: 'Rest', colspan: 5 },
                ],
            ],
        });
        const styles = () => nested(worksheet).map(({ style }) => [style.left, style.clipPath, style.paddingLeft]);

        // The left border of the table, 1 pixel, scrolls away too. "Four" starts at 150 pixels, and 120 pixels of its
        // three columns that are not frozen are under the frozen columns.
        scroll(worksheet, 121);
        expect(styles()).to.eql([
            ['50px', '', ''],
            ['30px', 'inset(0px 0px 0px 120px)', '122px'],
            ['', '', ''],
        ]);

        // All of its columns that are not frozen scrolled away
        scroll(worksheet, 451);
        expect(styles()[1]).to.eql(['-150px', 'inset(0px 0px 0px 300px)', '302px']);

        scroll(worksheet, 0);
        expect(styles()).to.eql([
            ['', '', ''],
            ['', '', ''],
            ['', '', ''],
        ]);
    });

    it('gives a nested header the span of its columns that are not hidden', () => {
        const worksheet = create({
            freezeColumns: 0,
            columns: [{}, { type: 'hidden' }],
            nestedHeaders: [
                [
                    { title: 'First', colspan: 2 },
                    { title: 'Rest', colspan: 7 },
                ],
            ],
        });
        const spans = () => nested(worksheet).map((cell) => (cell.style.display === 'none' ? 0 : cell.colSpan));
        expect(spans()).to.eql([2, 7]);

        // "First" is over the columns A and C, because column B has the type hidden
        worksheet.hideColumn(2);
        expect(spans()).to.eql([1, 7]);
        worksheet.hideColumn(0);
        expect(spans()).to.eql([0, 7]);
        worksheet.hideColumn(5);
        expect(spans()).to.eql([0, 6]);

        worksheet.insertColumn(1);
        expect(spans()).to.eql([0, 7]);
        worksheet.undo();
        expect(spans()).to.eql([0, 6]);

        worksheet.showColumn([0, 2, 5]);
        expect(spans()).to.eql([2, 7]);
    });

    it('places the frozen columns after a hidden column, and again after setWidth', async () => {
        const worksheet = create({}, 250);

        worksheet.setWidth(0, 60);
        await Promise.resolve();
        expect(lefts(worksheet.headerContainer)).to.eql(['50px', '110px', '']);

        worksheet.hideColumn(0);
        expect(worksheet.headers[1].style.left).to.equal('50px');
        expect(worksheet.columns.getFreezeWidth()).to.equal(100);

        worksheet.showColumn(0);
        expect(worksheet.headers[1].style.left).to.equal('110px');
    });

    it('places a merged range over the frozen columns and the frozen rows at its first column', () => {
        const worksheet = create({ freezeRows: 2, mergeCells: { A1: [2, 1], A2: [1, 3] } }, 250);

        expect(worksheet.getCell('A1').style.left).to.equal('50px');
        // The range starts in a frozen row, so it has the place of its header
        expect(worksheet.getCell('A2').style.left).to.equal('50px');
        expect(worksheet.getCell('B3').style.left).to.equal('249px');
    });

    for (const source of [false, true]) {
        it(`places the cells of a range that splits after a scroll, ${source ? 'with' : 'without'} a row source`, async () => {
            const row = (y: number) => Array.from({ length: 10 }, (_, x) => `${x}:${y}`);
            const options: Options = source ? { data: undefined, minDimensions: [10, 1], rowSource: { count: 5, row } } : {};
            const worksheet = create({ mergeCells: { A2: [2, 2] }, ...options }, 250);

            worksheet.removeMerge('A2');
            await Promise.resolve();

            for (const name of ['A2', 'B2', 'A3', 'B3']) {
                expect([worksheet.getCell(name).style.left, worksheet.getCell(name).classList.contains('jss_freezed')]).to.eql(['249px', true]);
            }
        });
    }

    it('places the cells of the rows that an insert or an undo adds after a scroll', async () => {
        const worksheet = create({}, 250);
        const placed = (y: number) => worksheet.records[y].slice(0, 3).map(({ element }) => [element.style.left, element.classList.contains('jss_freezed')]);
        const expected = [
            ['249px', true],
            ['249px', true],
            ['', false],
        ];

        worksheet.insertRow(1, 1);
        await Promise.resolve();
        expect(placed(2)).to.eql(expected);

        worksheet.deleteRow(3, 1);
        scroll(worksheet, 0);
        scroll(worksheet, 250);
        worksheet.undo();
        await Promise.resolve();
        expect(placed(3)).to.eql(expected);
    });

    it('places the frozen columns once for a loop of setWidth, and for a loop of hideColumn over other columns', async () => {
        const nestedHeaders = [
            [
                { title: 'N', colspan: 4 },
                { title: 'M', colspan: 6 },
            ],
        ];
        const worksheet = create({ nestedHeaders }, 250);
        let reads = 0;
        Object.defineProperty(worksheet.content, 'scrollLeft', {
            get() {
                reads++;
                return 250;
            },
            configurable: true,
        });
        const countReads = async (action: () => void) => {
            reads = 0;
            action();
            const during = reads;
            await Promise.resolve();
            return [during, reads];
        };
        const before = nested(worksheet)[0].style.clipPath;

        // The placement of the new worksheet comes first
        await Promise.resolve();
        // A loop reads as often as one call, and only after the loop
        const one = await countReads(() => worksheet.setWidth(9, 60));
        expect(one[0]).to.equal(0);
        expect(await countReads(() => [2, 3, 4].forEach((x) => worksheet.setWidth(x, 60)))).to.eql(one);
        // The columns C and D are narrower, so less of the nested header is under the frozen columns
        expect([before, nested(worksheet)[0].style.clipPath]).to.eql(['inset(0px 0px 0px 200px)', 'inset(0px 0px 0px 120px)']);

        const hidden = await countReads(() => worksheet.hideColumn(8));
        expect(await countReads(() => [5, 6].forEach((x) => worksheet.hideColumn(x)))).to.eql(hidden);

        const frozen = await countReads(() => worksheet.setWidth(0, 70));
        expect(await countReads(() => [0, 1].forEach((x) => worksheet.setWidth(x, 80)))).to.eql(frozen);
        expect(lefts(worksheet.headerContainer)).to.eql(['50px', '130px', '']);
    });

    it('draws the line of the frozen pane on the last nested header that shows', () => {
        const nestedHeaders = [
            [
                { title: 'N', colspan: 1 },
                { title: 'M', colspan: 1 },
                { title: 'O', colspan: 8 },
            ],
        ];
        const worksheet = create({ nestedHeaders }, 250);
        const lines = () => nested(worksheet).map((cell) => cell.classList.contains('jss_freezed_last'));

        expect(lines()).to.eql([false, true, false]);
        worksheet.hideColumn(1);
        expect(lines()).to.eql([true, false, false]);
        worksheet.showColumn(1);
        expect(lines()).to.eql([false, true, false]);
    });

    it('removes the place of a frozen column from a row that an undo gives back when the column is not frozen now', async () => {
        const worksheet = create({}, 250);
        worksheet.deleteRow(3, 1);
        worksheet.setFreeze(0, 1);
        worksheet.undo();
        await Promise.resolve();
        const cells = worksheet.records[3].slice(0, 2).map(({ element }) => [element.style.left, element.classList.contains('jss_freezed')]);
        expect(cells).to.eql([
            ['249px', true],
            ['', false],
        ]);
    });

    it('keeps the frozen columns in their place after a change in a hidden worksheet', async () => {
        const worksheet = create({ filters: true, mergeCells: { A4: [2, 2] } }, 250);
        const { content } = worksheet;
        const places = () => [
            ...lefts(worksheet.headerContainer),
            ...lefts(worksheet.filter!),
            ...worksheet.records.flatMap((row) => row.slice(0, 3).map(({ element }) => element.style.left)),
        ];
        const before = places();
        expect(before.slice(0, 3)).to.eql(['50px', '150px', '']);

        // A hidden element has the scroll position 0, and gets its position back when it shows
        content.checkVisibility = () => false;
        Object.defineProperty(content, 'scrollLeft', { get: () => 0, configurable: true });
        const actions = [
            () => worksheet.deleteRow(0, 1),
            () => worksheet.insertRow(1, 1),
            () => worksheet.moveRow(0, 1),
            () => worksheet.setWidth(5, 90),
            () => worksheet.hideColumn(5),
        ];
        for (const action of actions) {
            action();
            await Promise.resolve();
        }
        expect(places()).to.eql(before);
        worksheet.removeMerge('A4');
        await Promise.resolve();
        for (const row of worksheet.records) {
            expect(row.slice(0, 3).map(({ element }) => element.style.left)).to.eql(['249px', '249px', '']);
        }
    });

    it('places the frozen columns at a scroll to the start after setFreeze in a hidden worksheet', () => {
        const worksheet = create({}, 250);
        const { content } = worksheet;
        const cells = () => worksheet.records[0].slice(0, 3).map(({ element }) => element.style.left);
        content.checkVisibility = () => false;
        Object.defineProperty(content, 'scrollLeft', { value: 0, configurable: true });
        worksheet.setFreeze(undefined, 1);
        expect(cells()).to.eql(['249px', '', '']);

        // The worksheet shows, and its first scroll goes to the start
        content.checkVisibility = () => true;
        content.dispatchEvent(new window.Event('scroll'));
        expect(cells()).to.eql(['', '', '']);
    });

    it('gives the cells of a removed merged range the place of the frozen columns after setFreeze', async () => {
        const worksheet = create({ mergeCells: { B2: [1, 2], A4: [2, 1] } }, 250);
        const cells = (y: number) =>
            worksheet.records[y]
                .slice(0, 3)
                .map(({ element }) => [element.style.left, ...['jss_freezed', 'jss_freezed_last'].map((name) => element.classList.contains(name))]);
        worksheet.setFreeze(undefined, 1);
        worksheet.removeMerge('B2');
        await Promise.resolve();
        expect(cells(2)).to.eql(cells(0));
        worksheet.setFreeze(undefined, 2);
        worksheet.replaceMerges({});
        await Promise.resolve();
        expect(cells(3)).to.eql(cells(0));
    });

    it('moves the next frozen headers during a resize of a frozen column with the mouse', async () => {
        const worksheet = create({}, 250);
        await new Promise((resolve) => setTimeout(resolve));
        const header = worksheet.headers[0];
        header.getBoundingClientRect = rect(50, 0, 100, 25);
        Object.defineProperty(header, 'offsetWidth', { value: 100 });
        const mouse = (type: string, x: number) => {
            const event = new window.MouseEvent(type, { bubbles: true, cancelable: true, buttons: 1, clientX: x });
            Object.defineProperty(event, 'offsetX', { value: x - 50 });
            Object.defineProperty(event, 'pageX', { value: x });
            header.dispatchEvent(event);
        };
        mouse('mousedown', 148);
        mouse('mousemove', 178);
        expect([worksheet.getWidth(0), worksheet.headers[1].style.left]).to.eql([130, '180px']);
        mouse('mouseup', 178);
        expect([worksheet.getWidth(0), worksheet.headers[1].style.left]).to.eql([130, '180px']);
    });
});

describe('A merged range over frozen and other columns (issue #309)', () => {
    // 6 columns of 100 pixels after the row numbers of 50 pixels. A and B are frozen, and the ranges go from B to D.
    const create = (options: Partial<Jspreadsheet.WorksheetOptions> = {}) =>
        jspreadsheet(root, {
            worksheets: [
                {
                    data: Array.from({ length: 6 }, (_, y) => Array.from('ABCDEF', (name) => `${name}${y + 1}`)),
                    freezeColumns: 2,
                    freezeRows: 1,
                    mergeCells: { B1: [3, 1], B3: [3, 2] },
                    tableOverflow: true,
                    tableWidth: '300px',
                    ...options,
                },
            ],
        })[0];
    const scroll = (worksheet: Worksheet, left: number) => {
        worksheet.content.scrollLeft = left;
        worksheet.content.dispatchEvent(new Event('scroll'));
    };
    const place = (worksheet: Worksheet, name: string) => {
        const cell = worksheet.getCell(name);
        return [cell.style.left, cell.style.getPropertyValue('--jss-clipped'), cell.classList.contains('jss_clipped')];
    };
    // The rules of the style sheet, which the tests do not load
    const addStyle = () => {
        const sheet = document.createElement('style');
        sheet.textContent = '.jss_worksheet td, .jss_worksheet td * { white-space: nowrap; }';
        root.appendChild(sheet);
    };

    it('scrolls to a range when its frozen columns are hidden', () => {
        const worksheet = create();
        worksheet.hideColumn(1);
        scroll(worksheet, 300);
        expect(worksheet.getCell('B3').classList.contains('jss_clipped')).to.equal(true);
        worksheet.updateSelectionFromCoords(0, 2, 0, 2);
        worksheet.right();
        expect(worksheet.selection.range!.map(Number)).to.eql([1, 2, 1, 2]);
        expect(worksheet.content.scrollLeft).to.equal(0);
        expect(worksheet.getCell('B3').classList.contains('jss_clipped')).to.equal(false);

        scroll(worksheet, 300);
        worksheet.openEditor(worksheet.getCell('B3'));
        expect([worksheet.content.scrollLeft, worksheet.getCell('B3').classList.contains('jss_clipped')]).to.eql([0, false]);
    });

    for (const [name, options, show] of [
        ['another page', { pagination: 3 }, (worksheet) => worksheet.page(1)],
        ['the rows that a search hid', { search: true }, (worksheet) => worksheet.search('')],
    ] as [string, Partial<Jspreadsheet.WorksheetOptions>, (worksheet: Worksheet) => void][]) {
        it(`marks the text that wraps in ${name} when its rows show`, async () => {
            const worksheet = create({ ...options, mergeCells: { B4: [3, 1], B5: [3, 1] }, style: { B5: 'white-space: normal' } });
            addStyle();
            worksheet.search(options.search ? 'A1' : '');
            await wait();
            scroll(worksheet, 121);
            worksheet.setValue('B4', 'other');
            show(worksheet);
            await wait();
            const marks = ['B4', 'B5'].map((cell) => ['jss_clipped', 'jss_clipped_lines'].map((mark) => worksheet.getCell(cell).classList.contains(mark)));
            expect(marks).to.eql([
                [true, false],
                [true, true],
            ]);
        });
    }
    const wait = () => new Promise((resolve) => setTimeout(resolve));
    const copy = (worksheet: Worksheet) => {
        // jsdom has no execCommand
        const execCommand = document.execCommand;
        document.execCommand = () => true;
        try {
            worksheet.copy(true);
        } finally {
            document.execCommand = execCommand;
        }
    };

    it('keeps its place after a paste, the undo and redo of it, and resetStyle', () => {
        const worksheet = create({ style: { E2: 'color: red' } });
        scroll(worksheet, 121);
        const placed = ['0px', '120px', true];
        const state = () => place(worksheet, 'B3');
        expect(state()).to.eql(placed);

        worksheet.updateSelectionFromCoords(4, 1, 4, 1);
        copy(worksheet);
        worksheet.updateSelectionFromCoords(1, 2, 1, 2);
        worksheet.paste(1, 2, 'E2');
        expect([worksheet.getValue('B3'), worksheet.getStyle('B3', 'color'), state()]).to.eql(['E2', 'red', placed]);
        worksheet.undo();
        expect([worksheet.getValue('B3'), worksheet.getStyle('B3', 'color'), state()]).to.eql(['B3', '', placed]);
        worksheet.redo();
        expect(state()).to.eql(placed);
        worksheet.resetStyle({ B3: 'color: blue' });
        expect([worksheet.getStyle('B3'), state()]).to.eql(['color: blue;', placed]);

        scroll(worksheet, 0);
        expect(place(worksheet, 'B3')).to.eql(['', '', false]);
    });

    it('does not give its place to other cells or to the options', () => {
        const worksheet = create({ style: { B3: 'color: red' } });
        worksheet.setValue('B3', '');
        scroll(worksheet, 121);
        for (const style of [worksheet.getStyle('B3'), (worksheet.getStyle() as Record<string, string>).B3, worksheet.getConfig().style!.B3]) {
            expect(style).to.include('color: red').and.not.include('left').and.not.include('clipped');
        }
        expect([worksheet.getStyle('B3', 'left'), worksheet.getStyle(undefined, 'left')]).to.eql(['', {}]);
        worksheet.updateSelectionFromCoords(1, 2, 1, 2);
        copy(worksheet);
        worksheet.paste(4, 4, worksheet.clipboard.data!);
        expect([worksheet.getStyle('E5', 'color'), ...place(worksheet, 'E5')]).to.eql(['red', '', '', false]);
        worksheet.paste(0, 5, worksheet.clipboard.data!);
        expect(place(worksheet, 'A6')).to.eql(['120px', '', false]);
    });

    it('marks content that an edit changes, and the cell of an open editor', () => {
        const worksheet = create({
            columns: [{}, { render: (cell, value) => (cell.innerHTML = `<div style="white-space: normal">${value}</div>`) }],
        });
        addStyle();
        scroll(worksheet, 121);
        const cell = worksheet.getCell('B3');
        const state = () => ['jss_clipped_lines', 'jss_editing'].map((name) => cell.classList.contains(name));
        expect(state()).to.eql([true, false]);
        for (const save of [true, false]) {
            worksheet.openEditor(cell);
            expect(state()).to.eql([true, true]);
            (cell.firstElementChild as HTMLInputElement).value = 'other';
            scroll(worksheet, 101);
            worksheet.closeEditor(cell, save);
            expect(state()).to.eql([true, false]);
            scroll(worksheet, 0);
            expect(state()).to.eql([false, false]);
            worksheet.openEditor(cell);
            scroll(worksheet, 121);
            worksheet.closeEditor(cell, save);
            expect(state()).to.eql([true, false]);
        }
    });

    it('keeps the place of content that has more than one line or a layout', () => {
        const worksheet = create();
        addStyle();
        const cell = worksheet.getCell('B3');
        const lines = (html: string) => {
            scroll(worksheet, 0);
            cell.innerHTML = html;
            scroll(worksheet, 121);
            return cell.classList.contains('jss_clipped_lines');
        };
        expect(['text', '<b>bold</b> text', '<div>text</div>', '<img alt="">', '<button>text</button>', '<svg><text>a</text></svg>'].map(lines)).to.eql([
            false,
            false,
            false,
            false,
            false,
            false,
        ]);
        cell.style.direction = 'rtl';
        expect(lines('text')).to.equal(true);
        cell.style.direction = '';
        // A box out of the flow would get wider
        expect(['float: right', 'position: absolute', 'position: relative'].map((style) => lines(`a <span style="${style}">b</span>`))).to.eql([
            true,
            true,
            false,
        ]);
        expect(['a<br>b', '<div style="display: flex"><i>a</i></div>', '<span style="display: inline-block">a</span>'].map(lines)).to.eql([true, true, true]);
    });

    it('marks the text that wraps, also after a change of the value or the style', () => {
        const worksheet = create();
        addStyle();
        const lines = () => worksheet.getCell('B3').classList.contains('jss_clipped_lines');
        scroll(worksheet, 121);
        expect(lines()).to.equal(false);
        worksheet.setStyle('B3', 'white-space', 'pre-wrap');
        expect(lines()).to.equal(true);
        worksheet.resetStyle({ B3: '' });
        expect(lines()).to.equal(false);
        worksheet.setValue('B3', 'a\n'.repeat(200));
        expect(lines())
            .to.equal(worksheet.getCell('B3').style.whiteSpace === 'pre-wrap')
            .and.equal(true);
        scroll(worksheet, 0);
        expect(lines()).to.equal(false);

        // The text can also wrap by another value, or by an element that a render puts in the cell
        worksheet.setValue('B3', 'text');
        worksheet.setStyle('B3', 'white-space', 'normal');
        scroll(worksheet, 121);
        expect(lines()).to.equal(true);
        worksheet.setStyle('B3', 'white-space', 'nowrap');
        expect(lines()).to.equal(false);
        scroll(worksheet, 0);
        worksheet.getCell('B3').innerHTML = '<div style="white-space: normal">text</div>';
        scroll(worksheet, 121);
        expect(lines()).to.equal(true);
    });

    it('clips only merged ranges, also when a frozen column is hidden', () => {
        const worksheet = create({ freezeColumns: 1, mergeCells: {} });
        scroll(worksheet, 121);
        worksheet.hideColumn(0);
        worksheet.columns.updateFreezePosition();
        expect(worksheet.table.querySelectorAll('.jss_clipped').length).to.equal(0);
    });

    it('keeps the right edge of the range at its last column', () => {
        const worksheet = create();

        // The left border of the table, 1 pixel, scrolls away too
        scroll(worksheet, 121);
        expect(place(worksheet, 'B1')).to.eql(['30px', '120px', true]);
        expect(place(worksheet, 'B3')).to.eql(['0px', '120px', true]);
        expect(place(worksheet, 'B2')).to.eql(['120px', '', false]);

        // C and D scrolled away, so only B shows
        scroll(worksheet, 301);
        expect(place(worksheet, 'B1')).to.eql(['-50px', '200px', true]);
        expect(place(worksheet, 'B3')).to.eql(['100px', '200px', true]);

        scroll(worksheet, 0);
        expect(place(worksheet, 'B1')).to.eql(['', '', false]);
        expect(place(worksheet, 'B3')).to.eql(['', '', false]);
    });

    it('follows the widths and the hidden columns of the range', async () => {
        const worksheet = create();
        scroll(worksheet, 301);
        worksheet.setWidth(2, 60);
        await wait();
        expect(place(worksheet, 'B3')).to.eql(['140px', '160px', true]);
        worksheet.hideColumn(3);
        await wait();
        expect(place(worksheet, 'B3')).to.eql(['240px', '60px', true]);
        worksheet.showColumn(3);
        await wait();
        expect(place(worksheet, 'B3')).to.eql(['140px', '160px', true]);
    });

    it('places a range that setMerge, removeMerge or an undo changes after a scroll', async () => {
        const worksheet = create({ mergeCells: {} });
        scroll(worksheet, 121);
        worksheet.setMerge('B3', 3, 1);
        await wait();
        expect(place(worksheet, 'B3')).to.eql(['0px', '120px', true]);
        worksheet.removeMerge('B3');
        await wait();
        expect(place(worksheet, 'B3')).to.eql(['120px', '', false]);
        worksheet.setMerge('B3', 3, 1);
        worksheet.undo();
        await wait();
        expect(place(worksheet, 'B3')).to.eql(['120px', '', false]);
        worksheet.redo();
        await wait();
        expect(place(worksheet, 'B3')).to.eql(['0px', '120px', true]);
        worksheet.setFreeze(0, 0);
        expect(place(worksheet, 'B3')).to.eql(['', '', false]);
    });

    it('gives the editor the width of the part that shows', () => {
        const worksheet = create();
        scroll(worksheet, 121);
        const cell = worksheet.getCell('B3') as HTMLTableCellElement;
        cell.getBoundingClientRect = rect(30, 50, 300, 24);
        worksheet.openEditor(cell);
        const editor = cell.firstElementChild as HTMLElement;
        expect(editor.style.width).to.equal('180px');
        scroll(worksheet, 151);
        expect(editor.style.width).to.equal('150px');
        scroll(worksheet, 0);
        expect(editor.style.width).to.equal('300px');
        worksheet.closeEditor(cell, false);
        expect(cell.textContent).to.equal('B3');
    });
});
