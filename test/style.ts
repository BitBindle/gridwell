import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet } from './support/jspreadsheet';

describe('Style', () => {
    it('Initial worksheet styles are not in the history', () => {
        const instance = jspreadsheet(root, {
            worksheets: [{ minDimensions: [2, 2], style: { A1: 'font-weight:bold' } }],
        });

        expect(instance[0].history.records.length).to.equal(0);

        instance[0].undo();
        expect(instance[0].getStyle('A1', 'font-weight')).to.equal('bold');
    });

    it('setStyle adds no history when ignoreHistoryAndEvents is true', () => {
        const instance = jspreadsheet(root, {
            worksheets: [{ minDimensions: [2, 2] }],
        });

        instance[0].setStyle('A1', 'color', 'red', false, true);
        instance[0].setStyle({ B1: 'color:blue' }, null, null, false, true);

        expect(instance[0].getStyle('A1', 'color')).to.equal('red');
        expect(instance[0].getStyle('B1', 'color')).to.equal('blue');
        expect(instance[0].history.records.length).to.equal(0);
    });

    it('setStyle adds the change to the history by default', () => {
        const instance = jspreadsheet(root, {
            worksheets: [{ minDimensions: [2, 2] }],
        });

        instance[0].setStyle('A1', 'color', 'red');
        expect(instance[0].history.records.length).to.equal(1);

        instance[0].undo();
        expect(instance[0].getStyle('A1', 'color')).to.equal('');
    });

    it('resetStyle adds no history when ignoreHistoryAndEvents is true', () => {
        const instance = jspreadsheet(root, {
            worksheets: [{ minDimensions: [2, 2] }],
        });

        instance[0].setStyle('A1', 'color', 'red', false, true);
        instance[0].resetStyle({ A1: 'font-weight:bold' }, true);

        expect(instance[0].getStyle('A1', 'color')).to.equal('');
        expect(instance[0].getStyle('A1', 'font-weight')).to.equal('bold');
        expect(instance[0].history.records.length).to.equal(0);
    });

    it('setStyle does not change the styles that it gets', () => {
        const instance = jspreadsheet(root, {
            worksheets: [{ minDimensions: [2, 2] }],
        });

        const styles = { A1: ['color:red', 'font-weight:bold'] };
        instance[0].setStyle(styles);

        expect(styles).to.eql({ A1: ['color:red', 'font-weight:bold'] });
        expect(instance[0].getStyle('A1', 'color')).to.equal('red');
        expect(instance[0].getStyle('A1', 'font-weight')).to.equal('bold');
    });

    it('setStyle keeps a value that has a colon', () => {
        const instance = jspreadsheet(root, {
            worksheets: [{ minDimensions: [2, 2] }],
        });

        instance[0].setStyle({ A1: 'background-image:url(http://example.com/a.png);color:red' });
        // The URL comes back quoted, as browsers serialize it
        expect(instance[0].getStyle('A1', 'background-image')).to.equal('url("http://example.com/a.png")');
        expect(instance[0].getStyle('A1', 'color')).to.equal('red');

        // Undo and redo read the style from the history
        instance[0].undo();
        expect(instance[0].getStyle('A1', 'background-image')).to.equal('');
        instance[0].redo();
        expect(instance[0].getStyle('A1', 'background-image')).to.equal('url("http://example.com/a.png")');
    });

    it('keeps a value that has a semicolon, also after undo and redo (issue #48)', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ minDimensions: [2, 2], style: { B1: 'color:red;background-image:url(data:image/png;base64,AAA=)' } }],
        })[0];
        const url = 'url(data:image/png;base64,iVBORw0KGgo=)';

        expect(worksheet.getStyle('B1', 'background-image')).to.contain('data:image/png;base64,AAA=');
        expect(worksheet.getStyle('B1', 'color')).to.equal('red');

        worksheet.setStyle({ A1: `background-image:${url};color:blue` });

        expect(worksheet.getStyle('A1', 'background-image')).to.contain('data:image/png;base64,iVBORw0KGgo=');
        expect(worksheet.getStyle('A1', 'color')).to.equal('blue');

        worksheet.undo();
        expect(worksheet.getStyle('A1', 'background-image')).to.equal('');

        worksheet.redo();
        expect(worksheet.getStyle('A1', 'background-image')).to.contain('data:image/png;base64,iVBORw0KGgo=');
        expect(worksheet.getStyle('A1', 'color')).to.equal('blue');
    });

    it('applies a value with a space after the colon, and toggles it off as a value without one (issue #67)', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ minDimensions: [2, 2], style: { A1: 'color: red', B1: 'color:red' } }] })[0];

        expect(worksheet.getStyle('A1', 'color')).to.equal('red');
        expect(worksheet.getStyle('B1', 'color')).to.equal('red');

        worksheet.setStyle({ A1: 'color: red', B1: 'color:red' });

        expect(worksheet.getStyle('A1', 'color')).to.equal('');
        expect(worksheet.getStyle('B1', 'color')).to.equal('');
        const record = worksheet.history.records[0] as Extract<(typeof worksheet.history.records)[number], { action: 'setStyle' }>;
        expect(record.newValue).to.eql({ A1: 'color:', B1: 'color:' });
        expect(record.oldValue).to.eql({ A1: 'color:red', B1: 'color:red' });
    });
});

describe('The option defaultAlignByClass', () => {
    const data = [
        ['a', 'b', 'c'],
        ['', '', ''],
    ];

    it('keeps the inline alignment of each cell without the option', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data }] });

        expect(worksheet.getStyle('A1')).to.equal('text-align: center;');
        expect(worksheet.table.className).to.not.contain('jss_align_');
    });

    it('gives the default alignment with a class on the table, and another alignment inline', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data, defaultAlignByClass: true, columns: [{}, { align: 'center' }, { align: 'right' }] }],
        });

        expect(worksheet.table.classList.contains('jss_align_center')).to.equal(true);
        expect(worksheet.getCell('A1').hasAttribute('style')).to.equal(false);
        expect(worksheet.getCell('B1').hasAttribute('style')).to.equal(false);
        expect(worksheet.getCell('C1').style.textAlign).to.equal('right');
        expect(worksheet.getStyle()).to.eql({ C1: 'text-align: right;', C2: 'text-align: right;' });
    });

    it('uses the class of defaultColAlign', () => {
        for (const align of ['left', 'right', 'justify'] as const) {
            const [worksheet] = jspreadsheet(root, {
                worksheets: [{ data, defaultAlignByClass: true, defaultColAlign: align, columns: [{}, { align: 'center' }, { align }] }],
            });

            expect(worksheet.table.classList.contains(`jss_align_${align}`)).to.equal(true);
            expect(worksheet.getCell('A1').hasAttribute('style')).to.equal(false);
            expect(worksheet.getCell('B1').style.textAlign).to.equal('center');
            expect(worksheet.getCell('C1').hasAttribute('style')).to.equal(false);
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
        }
    });

    it('leaves the inline style out of the cells of new rows and of the row source mode', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data, defaultAlignByClass: true }] });
        worksheet.insertRow();
        expect(worksheet.getCell('A3').hasAttribute('style')).to.equal(false);
        jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);

        const [large] = jspreadsheet(root, {
            worksheets: [{ minDimensions: [3, 1], tableOverflow: true, defaultAlignByClass: true, rowSource: { count: 1000, row: (y) => [y, '', 'x'] } }],
        });
        expect(large.getCell('A2').hasAttribute('style')).to.equal(false);
        expect(large.getCell('B2').hasAttribute('style')).to.equal(false);
    });

    it('sets and undoes an alignment on a cell with the default alignment', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data, defaultAlignByClass: true }] });

        worksheet.setStyle('A1', 'text-align', 'right');
        expect(worksheet.getStyle('A1', 'text-align')).to.equal('right');

        worksheet.undo();
        expect(worksheet.getStyle('A1', 'text-align')).to.equal('');
    });

    it('pastes a cell with the default alignment over a style, and the styles of the cells after it', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data, defaultAlignByClass: true, style: { B1: 'color:red', A2: 'text-align:right' } }],
        });

        // jsdom has no execCommand, which a copy calls
        const execCommand = document.execCommand;
        document.execCommand = () => true;
        try {
            worksheet.updateSelectionFromCoords(0, 0, 1, 0);
            worksheet.copy();
        } finally {
            document.execCommand = execCommand;
        }
        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        worksheet.paste(0, 1, worksheet.clipboard.data);

        expect(worksheet.getStyle('A2', 'text-align')).to.equal('');
        expect(worksheet.getStyle('B2', 'color')).to.equal('red');
        expect(worksheet.getStyle('B2', 'text-align')).to.equal('');

        worksheet.undo();
        expect(worksheet.getStyle('A2', 'text-align')).to.equal('right');
        expect(worksheet.getStyle('B2', 'color')).to.equal('');
    });
});
