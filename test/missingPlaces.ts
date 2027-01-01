import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

describe('Rows, columns, cells and pages that the table does not have (issue #354)', () => {
    let events: string[] = [];

    const load = (options: Jspreadsheet.WorksheetOptions = {}): Worksheet => {
        const [worksheet] = jspreadsheet(root, {
            confirm: () => true,
            worksheets: [
                {
                    data: [
                        ['a', 'b'],
                        ['c', 'd'],
                    ],
                    allowDeletingAllRows: true,
                    ...options,
                },
            ],
            onevent: (name) => void events.push(name),
        });
        events = [];
        return worksheet;
    };

    const withoutRows = () => {
        const worksheet = load();
        worksheet.deleteRow(0, 2);
        expect(worksheet.rows.length).to.equal(0);
        events = [];
        return worksheet;
    };

    const withoutColumns = () => {
        const worksheet = load();
        worksheet.deleteColumn(0, 2);
        expect(worksheet.headers.length).to.equal(0);
        events = [];
        return worksheet;
    };

    /** The calls that change something, which change nothing for a place that is not there. */
    const change = (worksheet: Worksheet, place: number, name: string) => {
        worksheet.updateSelectionFromCoords(0, 0, 1, 1);
        events = [];
        const steps = worksheet.history.records.length;
        worksheet.hideRow(place);
        worksheet.showRow([place]);
        worksheet.hideColumn(place);
        worksheet.showColumn([place]);
        worksheet.setHeight(place, 50);
        worksheet.setWidth(place, 50);
        worksheet.setWidth([place], [50]);
        worksheet.setComments(name, 'note');
        expect(worksheet.orderBy(place, 0)).to.equal(false);
        worksheet.hideColumn([]);
        worksheet.setWidth([], 50);
        worksheet.setComments({});
        expect(worksheet.history.records.length).to.equal(steps);
        expect(events).to.eql([]);
        expect(worksheet.getSelection()).to.eql([0, 0, 1, 1]);
    };

    /** The calls that read something. */
    const read = (worksheet: Worksheet, place: number, name: string) => {
        expect(worksheet.getHeight(place)).to.equal('');
        expect(worksheet.getWidth(place)).to.equal(0);
        expect(worksheet.getHeader(place)).to.equal('');
        expect(worksheet.getLabel(name)).to.equal('');
        expect(worksheet.getLabel(place, place)).to.equal('');
        expect(worksheet.getStyle(name)).to.equal('');
        expect(worksheet.getStyle(name, 'color')).to.equal('');
        expect(worksheet.getComments(name)).to.equal('');
        expect(worksheet.isReadOnly(name)).to.equal(false);
        expect(worksheet.isReadOnly(place, place)).to.equal(false);
        expect(() => worksheet.getCell(name)).to.throw(`The table has no cell ${name}`);
        expect(() => worksheet.getCellFromCoords(place, place)).to.throw(`The table has no cell ${place},${place}`);
    };

    it('changes nothing and reads empty values after the last row and column', () => {
        change(load(), 99, 'CV100');
        read(load(), 99, 'CV100');
    });

    it('changes nothing before the first row and column', () => {
        change(load(), -1, 'C3');
    });

    it('changes only the rows and columns of a list that are there', () => {
        const worksheet = load();
        worksheet.hideRow([9, 1]);
        expect(worksheet.rows.map((row) => row.element.style.display)).to.eql(['', 'none']);
        worksheet.hideColumn([9, 0]);
        expect(worksheet.headers.map((header) => header.style.display)).to.eql(['none', '']);
        worksheet.setWidth([9, 1, 0], [10, 20, 30]);
        expect(worksheet.getWidth()).to.eql([30, 20]);
        worksheet.undo();
        expect(worksheet.getWidth()).to.eql([100, 100]);
        worksheet.setComments({ Z9: 'x', A1: 'y' });
        expect(worksheet.getComments()).to.eql({ A1: 'y' });
        expect(worksheet.options.comments).to.eql({ A1: 'y' });
    });

    it('keeps the width of a column without a width in the list', () => {
        const worksheet = load();
        const widths: number[] = [];
        widths[1] = 50;
        worksheet.setWidth([0, 1], widths);
        expect(worksheet.getWidth()).to.eql([100, 50]);
        worksheet.undo();
        worksheet.redo();
        expect(worksheet.getWidth()).to.eql([100, 50]);
    });

    it('gives a column its first width back when the list had it twice', () => {
        const worksheet = load();
        worksheet.setWidth([0, 0], [40, 50]);
        worksheet.undo();
        expect(worksheet.getWidth()).to.eql([100, 100]);
    });

    it('adds no step for a list of columns without a width', () => {
        const worksheet = load();
        worksheet.setWidth([0, 1], []);
        expect(worksheet.history.canUndo()).to.equal(false);
        expect(events).to.eql([]);
    });

    it('hides the filter of a column whose number is a text', () => {
        const worksheet = load({ filters: true });
        worksheet.hideColumn('0' as unknown as number);
        expect((worksheet.filter!.children[1] as HTMLElement).style.display).to.equal('none');
        worksheet.showColumn('0' as unknown as number);
        expect((worksheet.filter!.children[1] as HTMLElement).style.display).to.equal('');
    });

    it('changes nothing with page() without pagination', () => {
        const worksheet = load();
        worksheet.page(0);
        worksheet.page(3);
        expect(worksheet.tbody.children.length).to.equal(2);
        expect(events).to.eql([]);
    });

    it('stays on the page for a page number that is not a number', () => {
        const worksheet = load({ pagination: 1 });
        worksheet.page(1);
        worksheet.page(NaN);
        expect(worksheet.view.pageNumber).to.equal(1);
        expect(worksheet.tbody.children[0]).to.equal(worksheet.rows[1].element);
    });

    it('gives the headers in the file of a table without rows', () => {
        const worksheet = load({ nestedHeaders: [[{ title: 'X', colspan: 2 }]] });
        worksheet.deleteRow(0, 2);
        expect(worksheet.clipboard.copy(false, ',', true, true, true)).to.equal('X,\r\nA,B');
        expect(worksheet.clipboard.copy(false, ',', true, false, true)).to.equal('');
    });

    it('selects and reads the places of the row source mode as others', () => {
        const worksheet = load({
            data: undefined,
            columns: [{}, {}],
            rowSource: { count: 100, row: (y: number) => [`a${y}`, `b${y}`] },
            tableOverflow: true,
            tableHeight: '200px',
        });
        worksheet.copy();
        expect(events).to.eql([]);
        worksheet.updateSelectionFromCoords(-1, -1, 9, 0);
        expect(worksheet.getSelection()).to.eql([0, 0, 1, 0]);
        worksheet.updateSelectionFromCoords(null, -1);
        expect(worksheet.getSelection()).to.eql([0, 0, 1, 0]);
        expect(worksheet.getHeight(99)).to.not.equal('');
        expect(worksheet.getHeight(100)).to.equal('');
        expect(worksheet.getHeight(-1)).to.equal('');
        events = [];
        worksheet.setHeight(100, 50);
        worksheet.hideRow(100);
        expect(events).to.eql([]);
    });

    it('selects nothing in the row source mode without columns', () => {
        const worksheet = load({ data: undefined, columns: [], minDimensions: [0, 0], rowSource: { count: 5, row: () => [] } });
        worksheet.selectAll();
        expect(worksheet.getSelection()).to.equal(null);
        expect(events).to.eql([]);
    });

    it('leaves out the comments of the options for cells that are not there', () => {
        expect(load({ comments: { Z9: 'x', A1: 'y' } }).getComments()).to.eql({ A1: 'y' });
    });

    it('selects the nearest cell for a place outside the table', () => {
        const worksheet = load();
        worksheet.updateSelectionFromCoords(-1, -1, 9, 0);
        expect(worksheet.getSelection()).to.eql([0, 0, 1, 0]);
    });

    it('shows the last page for a page after it, and the first page for one before it', () => {
        const worksheet = load({ pagination: 1 });
        worksheet.page(50);
        expect(worksheet.view.pageNumber).to.equal(1);
        expect(worksheet.tbody.children[0]).to.equal(worksheet.rows[1].element);
        expect(worksheet.pagination.children[0].textContent).to.equal('Showing page 2 of 2 entries');
        worksheet.page(-5);
        expect(worksheet.view.pageNumber).to.equal(0);
        expect(worksheet.tbody.children[0]).to.equal(worksheet.rows[0].element);
    });

    for (const [title, create] of [
        ['without rows', withoutRows],
        ['without columns', withoutColumns],
    ] as const) {
        describe(`in a table ${title}`, () => {
            it('selects nothing and copies nothing', () => {
                const worksheet = create();
                worksheet.selectAll();
                worksheet.updateSelectionFromCoords(0, 0, 1, 1);
                worksheet.updateSelectionFromCoords(0, null);
                worksheet.updateSelectionFromCoords(null, 0);
                expect(worksheet.getSelection()).to.equal(null);
                expect(events).to.eql([]);
                worksheet.copy();
                expect(worksheet.clipboard.data).to.equal('');
            });

            it('reads empty values of a cell', () => {
                const worksheet = create();
                expect(worksheet.getLabel('A1')).to.equal('');
                expect(worksheet.getStyle('A1')).to.equal('');
                expect(worksheet.isReadOnly('A1')).to.equal(false);
                expect(() => worksheet.getCell('A1')).to.throw('The table has no cell A1');
            });
        });
    }

    it('deletes columns of a table without rows, with undo and redo', () => {
        const worksheet = withoutRows();
        worksheet.deleteColumn(0, 1);
        expect(worksheet.getHeaders()).to.equal('A');
        worksheet.undo();
        expect(worksheet.getHeaders()).to.equal('A,B');
        worksheet.undo();
        expect(worksheet.getData()).to.eql([
            ['a', 'b'],
            ['c', 'd'],
        ]);
        worksheet.redo();
        worksheet.redo();
        expect(worksheet.headers.length).to.equal(1);
    });

    it('deletes columns of a table without rows with shiftColumns', () => {
        const worksheet = withoutRows();
        worksheet.shiftColumns(0, 1, false);
        expect(worksheet.headers.length).to.equal(1);
    });

    it('inserts the first column of a table without columns before or after a place, with undo and redo', () => {
        for (const insertBefore of [true, false]) {
            const worksheet = withoutColumns();
            worksheet.insertColumn(1, 0, insertBefore);
            expect(worksheet.getData()).to.eql([[''], ['']]);
            worksheet.insertRow(['n'], 0, true);
            expect(worksheet.getData()).to.eql([['n'], [''], ['']]);
            for (let i = 0; i < 3; i++) {
                worksheet.undo();
            }
            expect(worksheet.getData()).to.eql([
                ['a', 'b'],
                ['c', 'd'],
            ]);
            for (let i = 0; i < 3; i++) {
                worksheet.redo();
            }
            expect(worksheet.getData()).to.eql([['n'], [''], ['']]);
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
        }
    });
});
