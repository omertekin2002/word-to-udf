/**
 * Properties of a table's rows and cells: page breaks and hidden rows, vertical alignment, heights,
 * decimal tab stops, the empty cells the format needs, and what is only reported.
 */

const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

const r = (text, rPr = '') => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (text, pPr = '', rPr = '') => `<w:p>${pPr && `<w:pPr>${pPr}</w:pPr>`}${r(text, rPr)}</w:p>`;
// rows: arrays of cells, or { trPr, cells }; a cell is its content, or [content, tcPr]
const table = (rows, tblPr = '') => `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>` +
    rows.map(row => {
        const { trPr = '', cells } = Array.isArray(row) ? { cells: row } : row;
        return `<w:tr>${trPr && `<w:trPr>${trPr}</w:trPr>`}` + cells.map(cell => {
            const [content, tcPr = ''] = [].concat(cell);
            return `<w:tc><w:tcPr>${tcPr}</w:tcPr>${content}</w:tc>`;
        }).join('') + '</w:tr>';
    }).join('') + '</w:tbl>';
const tableStyle = (id, inner) => `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/>${inner}</w:style>`;
const useStyle = id => `<w:tblStyle w:val="${id}"/>`;
const BREAK = '<w:pageBreakBefore/>';
const valign = value => `<w:vAlign w:val="${value}"/>`;
const VMERGE = '<w:vMerge w:val="restart"/>';
const codes = parsed => findingSummaries(parsed.findings).map(({ code, count }) => `${code} ${count}`);
const examples = (parsed, code) => findingSummaries(parsed.findings).find(finding => finding.code === code)?.examples;
const cellsOf = doc => [...doc.querySelectorAll('elements > table > row > cell')];
const kinds = doc => [...doc.querySelector('elements').children].map(el => el.tagName);
const cellText = (cell, content) => [...cell.querySelectorAll('content')].map(run => textOf(run, content)).join('');

test('Page break before on a table\'s first paragraph breaks the page before the table', async () => {
    const { doc, parsed } = await convertBody(p('Önce') + table([[p('a', BREAK), p('b')], [p('c'), p('d')]]) + p('Sonra'));
    assert.deepEqual(kinds(doc).slice(0, 3), ['paragraph', 'page-break', 'table']);
    assert.deepEqual(codes(parsed), []);

    // From the paragraph's style and the table's; an explicit off wins
    const styles = `<w:style w:type="paragraph" w:styleId="Ek"><w:name w:val="Ek"/><w:pPr>${BREAK}</w:pPr></w:style>` +
        tableStyle('T', `<w:pPr>${BREAK}</w:pPr>`);
    const breaks = async body => kinds((await convertBody(p('Önce') + body, { styles })).doc).filter(tag => tag === 'page-break').length;
    assert.equal(await breaks(table([[p('a', '<w:pStyle w:val="Ek"/>'), p('b')]])), 1);
    assert.equal(await breaks(table([[p('a'), p('b')]], useStyle('T'))), 1);
    assert.equal(await breaks(table([[p('a', '<w:pageBreakBefore w:val="0"/>'), p('b')]], useStyle('T'))), 0);
    // Not a later paragraph of the cell, nor another cell's
    assert.equal(await breaks(table([[p('a') + p('a2', BREAK), p('b')]])), 0);
});

test('Page break before in a later row is reported, once per row', async () => {
    const { doc, parsed } = await convertBody(table([[p('a'), p('b')], [p('yeni sayfa', BREAK), p('d', BREAK)], [p('e'), p('f')]]));
    assert.ok(!kinds(doc).includes('page-break'));
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'rowPageBreaks', count: 1, examples: ['yeni sayfa'] }]);
});

test('Page break before in the first row but not in its first cell is reported', async () => {
    const { doc, parsed } = await convertBody(p('Önce') + table([[p('a'), p('b', BREAK)], [p('c'), p('d')]]));
    assert.ok(!kinds(doc).includes('page-break'));
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'rowPageBreaks', count: 1, examples: ['a'] }]);
    // The table that opens the document is at the top of a page already
    assert.deepEqual(codes((await convertBody(table([[p('a'), p('b', BREAK)]]))).parsed), []);
});

test('vertical alignment comes from the cell, else the conditional formats, else the table style', async () => {
    const styles = tableStyle('T', `<w:tcPr>${valign('center')}</w:tcPr>` +
        `<w:tblStylePr w:type="firstRow"><w:tcPr>${valign('bottom')}</w:tcPr></w:tblStylePr>`);
    const { doc, parsed } = await convertBody(table([[p('a'), [p('b'), valign('top')]], [p('c'), [p('d'), valign('bottom')]]],
        useStyle('T') + '<w:tblLook w:firstRow="1" w:firstColumn="0" w:noHBand="1" w:noVBand="1"/>'), { styles });
    assert.deepEqual(cellsOf(doc).map(cell => cell.getAttribute('align')), ['bottom', null, 'vcenter', 'bottom']);
    assert.deepEqual(codes(parsed), []);
});

test('text in the middle of a vertically merged cell is reported, at the top it isn\'t', async () => {
    const merged = (align, text = 'Birleşik') => table([[[p(text), VMERGE + align], p('a')], [[p(''), '<w:vMerge/>'], p('b')]]);
    assert.deepEqual(codes((await convertBody(merged(valign('center')))).parsed), ['cellLayout 1']);
    assert.deepEqual(codes((await convertBody(merged(valign('bottom')))).parsed), ['cellLayout 1']);
    assert.deepEqual(codes((await convertBody(merged(''))).parsed), []);
    assert.deepEqual(codes((await convertBody(merged(valign('center'), ''))).parsed), []);
});

test('the space a row\'s height leaves is written around one cell\'s text, by its vertical alignment', async () => {
    const height = value => `<w:trHeight w:val="${value}"/>`;
    const spaces = async (cells, trPr) => {
        const { doc, xml } = await convertBody(table([{ trPr, cells }]));
        assert.doesNotMatch(xml, /height=/);
        return cellsOf(doc).map(cell => {
            const paragraphs = [...cell.querySelectorAll('paragraph')];
            return [paragraphs[0].getAttribute('SpaceAbove'), paragraphs[paragraphs.length - 1].getAttribute('SpaceBelow')].map(Number);
        });
    };
    // 3 cm: about 85 points, one 12-point line
    assert.deepEqual(await spaces([p('İmza'), p('')], height(1701)), [[0, 0], [0, 70.6]]);
    assert.deepEqual(await spaces([p('İmza'), p('Kaşe')], height(1701)), [[0, 70.6], [0, 0]]);
    assert.deepEqual(await spaces([[p('İmza'), valign('bottom')], p('Kaşe')], height(1701)), [[70.6, 0], [0, 0]]);
    const [[above, below]] = await spaces([[p('İmza'), valign('center')], p('Kaşe')], height(1701));
    assert.ok(Math.abs(above - below) <= 0.2 && Math.abs(above + below - 70.6) < 0.01);
    // No space for a row its text fills, or that is a line high
    assert.deepEqual(await spaces([p('uzun metin '.repeat(60)), p('b')], height(1701)), [[0, 0], [0, 0]]);
    assert.deepEqual(await spaces([p('a'), p('b')], height(400)), [[0, 0], [0, 0]]);
});

test('an empty cell the format needs is no taller than the row\'s text', async () => {
    const small = '<w:sz w:val="14"/>';
    const tiny = text => p(text, `<w:rPr>${small}</w:rPr>`, small);
    const { doc } = await convertBody(table([
        [[tiny('Birleşik'), VMERGE], tiny('a')],
        [['<w:p/>', '<w:vMerge/>'], tiny('b')],
        { trPr: '<w:gridBefore w:val="1"/>', cells: [tiny('c')] }
    ]));
    const empty = cellsOf(doc).filter(cell => cell.querySelector('content').getAttribute('length') === '0');
    assert.deepEqual(empty.map(cell => cell.querySelector('content').getAttribute('size')), ['7', '7']);
});

test('a cell\'s text goes to its decimal tab stop, as Word aligns it without a tab', async () => {
    const stop = '<w:tabs><w:tab w:val="decimal" w:pos="2000"/></w:tabs>';
    const tabs = async (content, inCell = true) => {
        const { doc } = await convertBody(inCell ? table([[content, p('b')]]) : content);
        return doc.querySelectorAll('tab').length;
    };
    assert.equal(await tabs(p('1.250,00', stop)), 1);
    assert.equal(await tabs(p('1.250,00', stop), false), 0);
    assert.equal(await tabs(p('1.250,00', stop + '<w:jc w:val="right"/>')), 0);
    assert.equal(await tabs(`<w:p><w:pPr>${stop}</w:pPr><w:r><w:tab/><w:t>1,5</w:t></w:r></w:p>`), 1);
    assert.equal(await tabs(`<w:p><w:pPr>${stop}</w:pPr></w:p>`), 0);
    // A stop the text starts after, or past the cell's end, moves nothing
    assert.equal(await tabs(p('1,5', stop + '<w:ind w:left="2400"/>')), 0);
    assert.equal(await tabs(p('1,5', stop + '<w:ind w:left="2400" w:hanging="2400"/>')), 1);
    assert.equal(await tabs(p('1,5', stop.replace('2000', '4600'))), 0);
});

test('a cell\'s amount at its decimal stop doesn\'t wrap in an editor that lines it up at its first point', async () => {
    const cell = async (text, position, font = 'Times New Roman') => {
        const { doc } = await convertBody(table([[p(text, `<w:tabs><w:tab w:val="decimal" w:pos="${position}"/></w:tabs>`,
            `<w:rFonts w:ascii="${font}" w:hAnsi="${font}"/>`), p('b')]]));
        const paragraph = doc.querySelector('cell paragraph');
        return [paragraph.querySelectorAll('tab').length, paragraph.getAttribute('TabSet').split(',')[0]];
    };
    assert.deepEqual(await cell('1.250.000,00', 2000), [1, '115.0:2:0']);
    // The cell's text is 214.2 pt wide, so its amount ends before that
    assert.deepEqual(await cell('1.250.000,00 TL', 4100), [1, '213.5:2:0']);
    // In a font whose widths are only guessed too, so that large and small amounts still stand in one column
    assert.deepEqual(await cell('1.250.000,00', 3900, 'Tahoma'), await cell('92,40', 3900, 'Tahoma'));
    assert.match((await cell('1.250.000,00', 3900, 'Tahoma')).join(), /^1,21\d\.\d:2:0$/);
    // A text that isn't such an amount keeps the decimal stop, and gets the tab only with room after its first point
    assert.deepEqual(await cell('28.12.2026', 2000), [1, '100.0:3:0']);
    assert.deepEqual(await cell('28.12.2026', 3900), [0, '195.0:3:0']);
});

test('a row hidden with its paragraph marks is left out and its text reported', async () => {
    const hidden = text => p(text, '<w:rPr><w:vanish/></w:rPr>', '<w:vanish/>');
    const { doc, content, parsed } = await convertBody(table([[p('a'), p('b')], [hidden('gizli'), hidden('')], [p('c'), p('d')]]));
    assert.deepEqual(cellsOf(doc).map(cell => cellText(cell, content)), ['a', 'b', 'c', 'd']);
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'hiddenText', count: 1, examples: ['gizli'] }]);
    assert.equal(parsed.findings[0].occurrences[0].location.row, 2);

    const whole = await convertBody(p('Önce') + table([[hidden('x'), hidden('y')]]) + p('Sonra'));
    assert.ok(!kinds(whole.doc).includes('table'));
    assert.deepEqual(codes(whole.parsed), ['hiddenText 2']);

    // A shown mark or any shown text keeps the row
    const kept = async cell => cellsOf((await convertBody(table([[hidden('x'), cell], [p('c'), p('d')]]))).doc).length;
    assert.equal(await kept(p('y', '', '<w:vanish/>')), 4);
    assert.equal(await kept(p('y', '<w:rPr><w:vanish/></w:rPr>')), 4);

    // A tracked deletion is still reported
    const deleted = '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:del w:id="1" w:author="a"><w:r><w:delText>eski</w:delText></w:r></w:del></w:p>';
    assert.deepEqual(codes((await convertBody(table([[deleted, hidden('')], [p('c'), p('d')]]))).parsed), ['trackedChanges 1']);

    // A table style that hides text doesn't reach the table nested in its cell
    const nested = await convertBody(table([[table([[p('görünür'), p('b')]]) + p(''), p('')]], useStyle('Gizli')),
        { styles: tableStyle('Gizli', '<w:rPr><w:vanish/></w:rPr>') });
    assert.ok(nested.content.includes('görünür'));
});

test('a diagonal line is reported for its cell, in a table without borders too', async () => {
    const diagonal = edge => `<w:tcBorders><w:${edge} w:val="single" w:sz="4"/></w:tcBorders>`;
    const { parsed } = await convertBody(table([[[p('köşe'), diagonal('tl2br')], p('b')], [p('c'), [p('d'), diagonal('tr2bl')]]]));
    assert.deepEqual(examples(parsed, 'tableBorders'), ['köşe', 'd']);
    const none = await convertBody(table([[[p('köşe'), '<w:tcBorders><w:tl2br w:val="nil"/></w:tcBorders>'], p('b')]]));
    assert.deepEqual(codes(none.parsed), []);
});

test('right-to-left columns and the rows\' own alignment are reported as the table\'s place', async () => {
    const rows = [[p('a'), p('b')], [p('c'), p('d')]];
    assert.deepEqual(codes((await convertBody(table(rows, '<w:bidiVisual/>'))).parsed), ['tablePlacement 1']);
    assert.deepEqual(codes((await convertBody(table(rows, '<w:bidiVisual w:val="0"/>'))).parsed), []);

    const centred = '<w:jc w:val="center"/>';
    const all = await convertBody(table(rows.map(cells => ({ trPr: centred, cells }))));
    assert.deepEqual(findingSummaries(all.parsed.findings), [{ code: 'tablePlacement', count: 1, examples: ['a'] }]);
    const second = await convertBody(table([rows[0], { trPr: centred, cells: rows[1] }]));
    assert.deepEqual(findingSummaries(second.parsed.findings), [{ code: 'tablePlacement', count: 1, examples: ['c'] }]);
});
