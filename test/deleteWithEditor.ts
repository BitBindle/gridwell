import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet } from './support/jspreadsheet';

type Handler = (instance: Jspreadsheet.WorksheetInstance) => void;

describe('A delete that closes an editor whose handler changes the rows or columns (issue #362)', () => {
    /** Open an editor in C3 of a table with the columns and rows 0 to 4, and delete rows or columns with a handler of oneditionend. */
    function load(handler: Handler, options: Partial<Jspreadsheet.WorksheetOptions> = {}) {
        let ends = false;
        const deleted: unknown[] = [];
        const worksheet = jspreadsheet(root, {
            confirm: () => true,
            worksheets: [{ data: [0, 1, 2, 3, 4].map((y) => [0, 1, 2, 3, 4].map((x) => `${x}${y}`)), ...options }],
            oneditionend(instance) {
                if (ends) {
                    ends = false;
                    handler(instance);
                }
            },
            ondeleterow: (_, rows) => void deleted.push(rows),
            ondeletecolumn: (_, columns) => void deleted.push(columns),
        })[0];
        const start = worksheet.getData();
        return {
            worksheet,
            deleted,
            /** The first digits of the columns, and the last ones of the rows. */
            columns: () => worksheet.headers.map((_, x) => `${worksheet.options.data![0][x] as string}`.charAt(0)).join(''),
            rows: () => worksheet.options.data!.map((row) => `${row[0] as string}`.charAt(1)).join(''),
            run(action: Handler) {
                worksheet.openEditor(worksheet.getCellFromCoords(2, 2));
                ends = true;
                action(worksheet);
                expect(ends).to.equal(false);
                expect(worksheet.editor.isOpen()).to.equal(false);
            },
            /** Undo and redo all steps. */
            check() {
                const end = worksheet.getData();
                while (worksheet.history.canUndo()) {
                    worksheet.undo();
                }
                expect(worksheet.getData()).to.eql(start);
                while (worksheet.history.canRedo()) {
                    worksheet.redo();
                }
                expect(worksheet.getData()).to.eql(end);
            },
        };
    }

    const cases: [name: string, row: Handler, column: Handler, left: string, positions: number[] | null][] = [
        ['deletes the same ones', (w) => w.deleteRow(2, 2), (w) => w.deleteColumn(2, 2), '014', null],
        ['deletes one of them', (w) => w.deleteRow(2, 1), (w) => w.deleteColumn(2, 1), '014', [2]],
        ['deletes one before them', (w) => w.deleteRow(0, 1), (w) => w.deleteColumn(0, 1), '14', [1, 2]],
        ['moves one before them', (w) => w.moveRow(4, 0), (w) => w.moveColumn(4, 0), '401', [3, 4]],
        ['moves one of them away', (w) => w.moveRow(3, 0), (w) => w.moveColumn(3, 0), '3014', [3]],
    ];
    for (const [name, row, column, left, positions] of cases) {
        it(`deletes the rows of the call when the handler ${name}`, () => {
            const { run, rows, deleted, check } = load(row);
            run((worksheet) => worksheet.deleteRow(2, 2));
            expect(rows()).to.equal(left);
            expect(deleted.at(-1)).to.eql(positions ?? [2, 3]);
            expect(deleted.length).to.equal(name.startsWith('deletes one') ? 2 : 1);
            check();
        });

        it(`deletes the columns of the call when the handler ${name}`, () => {
            const { run, columns, deleted, check } = load(column);
            run((worksheet) => worksheet.deleteColumn(2, 2));
            expect(columns()).to.equal(left);
            expect(deleted.at(-1)).to.eql(positions ?? [2, 3]);
            expect(deleted.length).to.equal(name.startsWith('deletes one') ? 2 : 1);
            check();
        });
    }

    it('keeps the last row when the handler deletes the other ones', () => {
        const { run, rows, deleted, check } = load((worksheet) => {
            worksheet.deleteRow(4, 1);
            worksheet.deleteRow(0, 2);
        });
        run((worksheet) => worksheet.deleteRow(2, 2));
        expect(rows()).to.equal('3');
        expect(deleted.at(-1)).to.eql([0]);
        check();
    });

    it('keeps the last column when the handler deletes the other ones', () => {
        const { run, columns, check } = load((worksheet) => {
            worksheet.deleteColumn(3, 2);
            worksheet.deleteColumn(0, 2);
        });
        run((worksheet) => worksheet.deleteColumn(2, 2));
        expect(columns()).to.equal('2');
        check();
    });

    it('keeps the last column when the handler deletes the ones after it', () => {
        const { run, columns, check, deleted } = load((worksheet) => {
            worksheet.deleteColumn(0, 2);
            worksheet.deleteColumn(1, 2);
        });
        run((worksheet) => worksheet.deleteColumn(2, 1));
        expect(columns()).to.equal('2');
        expect(deleted).to.eql([
            [0, 1],
            [1, 2],
        ]);
        check();
    });

    it('keeps the first column when the handler deletes all the other ones', () => {
        let ends = true;
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['a', 'b'],
                        ['c', 'd'],
                    ],
                },
            ],
            oneditionend(instance) {
                if (ends) {
                    ends = false;
                    instance.deleteColumn(1);
                }
            },
        })[0];
        worksheet.openEditor(worksheet.getCellFromCoords(0, 0));
        expect(worksheet.deleteColumn(0)).to.equal(false);
        expect(worksheet.getData()).to.eql([['a'], ['c']]);
    });

    it('deletes the rows of the call when the handler sorts them in another order', () => {
        const { run, rows, deleted, check } = load((worksheet) => worksheet.orderBy(0, 1));
        run((worksheet) => worksheet.deleteRow(2, 2));
        expect(rows()).to.equal('410');
        expect(deleted).to.eql([[1, 2]]);
        check();
    });

    it('keeps the search that the handler starts', () => {
        const { worksheet, run } = load((instance) => instance.search('04'), { search: true });
        run((instance) => instance.deleteRow(2, 1));
        expect(worksheet.view.results).to.eql([3]);
        worksheet.undo();
        expect(worksheet.rows.every(({ element }) => element.style.display !== 'none')).to.equal(true);
    });

    it('asks once before it clears a search', () => {
        const questions: string[] = [];
        const { worksheet, run, rows } = load((instance) => instance.moveRow(4, 0), { search: true });
        worksheet.parent.config.confirm = (message) => {
            questions.push(message);
            return true;
        };
        worksheet.search('02');
        run((instance) => instance.deleteRow(2, 1));
        expect(rows()).to.equal('4013');
        expect(questions.length).to.equal(1);
    });

    it('deletes nothing when the handler sets other data', () => {
        const { worksheet, run, deleted } = load((instance) => instance.setData([['a'], ['b'], ['c'], ['d']]));
        run((instance) => instance.deleteRow(2, 2));
        expect(worksheet.getColumnData(0)).to.eql(['a', 'b', 'c', 'd']);
        expect(deleted).to.eql([]);
    });

    it('deletes the rows of the call during a search', () => {
        const { worksheet, run, rows, check } = load((instance) => instance.moveRow(4, 0), { search: true });
        worksheet.search('02');
        run((instance) => instance.deleteRow(2, 2));
        expect(rows()).to.equal('401');
        check();
    });
});
