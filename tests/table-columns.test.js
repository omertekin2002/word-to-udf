/**
 * A table's columns: how many it has, the columns each cell spans, and their widths (columnSpans, in
 * points). They come from the table grid (w:tblGrid), and from the cells' own widths and spans where
 * the grid is missing, short, without widths or only a placeholder.
 */

const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, findingSummaries, loadConverter } = require('./helpers');

const p = text => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const w = (width, type = 'dxa') => `<w:tcW w:w="${width}" w:type="${type}"/>`;
const span = n => `<w:gridSpan w:val="${n}"/>`;
// grid: the gridCol widths ('' for a w:gridCol without w:w), null for no w:tblGrid. rows: cells as
// [text, tcPr] or [text, tcPr, content after the text]
const table = ({ tblPr = '', grid = null, rows }) => `<w:tbl><w:tblPr>${tblPr}</w:tblPr>` +
    (grid ? `<w:tblGrid>${grid.map(width => (width === '' ? '<w:gridCol/>' : `<w:gridCol w:w="${width}"/>`)).join('')}</w:tblGrid>` : '') +
    rows.map(row => {
        const { trPr = '', cells } = Array.isArray(row) ? { cells: row } : row;
        return `<w:tr>${trPr && `<w:trPr>${trPr}</w:trPr>`}` +
            cells.map(([text, tcPr = '', after = '']) => `<w:tc><w:tcPr>${tcPr}</w:tcPr>${p(text)}${after}</w:tc>`).join('') + '</w:tr>';
    }).join('') + '</w:tbl>';
// An A4 page with 451.3 points between its margins
const sectPr = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>';

// What the UDF's first table has: its widths, and the colspans of each row's cells ('-' for a placeholder)
const layout = async (options, documentOptions = {}) => {
    const { doc, parsed } = await convertBody(table(options), documentOptions);
    const el = doc.querySelector('elements > table');
    const widths = el.getAttribute('columnSpans').split(',').map(Number);
    assert.equal(Number(el.getAttribute('columnCount')), widths.length);
    assert.ok(widths.every(width => Number.isInteger(width) && width >= 1), String(widths));
    const spans = [...el.children].map(row => [...row.children].map(cell => Number(cell.getAttribute('colspan') || 1)));
    for (const row of spans) assert.equal(row.reduce((sum, n) => sum + n, 0), widths.length);
    return { widths, spans, findings: Array.from(parsed.findings, finding => finding.code) };
};
const near = (actual, expected) => {
    assert.equal(actual.length, expected.length, String(actual));
    actual.forEach((width, i) => assert.ok(Math.abs(width - expected[i]) <= 1, `${actual} instead of ${expected}`));
};

test('a grid gives the widths, in points', async () => {
    const { widths } = await layout({ grid: [1500, 3000, 4500], rows: [[['a'], ['b'], ['c']]] });
    assert.deepEqual(widths, [75, 150, 225]);
});

test('grid columns without a usable width take the cells\' widths, else equal ones, and never NaN', async () => {
    const cells = [[['No', w(1000)], ['Açıklama', w(8000)]]];
    for (const grid of [['', ''], [0, 0], [-2000, 'x'], null]) {
        near((await layout({ grid, rows: cells })).widths, [50, 400]);
    }
    for (const grid of [['', ''], [0, 0], [-2000, -2000], null]) {
        const { widths, findings } = await layout({ grid, rows: [[['a'], ['b']]] }, { sectPr });
        near(widths, [226, 226]);
        assert.deepEqual(findings, []);
    }
    // One column's width is known: the other takes the rest of the table's own width
    near((await layout({ tblPr: '<w:tblW w:w="6000" w:type="dxa"/>', grid: [2000, ''], rows: [[['a'], ['b']]] })).widths, [100, 200]);
});

test('a table without a grid has the columns of its widest row, though its first row is merged', async () => {
    for (const grid of [null, [3000], [3000, 3000]]) {
        const { widths, spans } = await layout({
            grid,
            rows: [[['Başlık', w(9000) + span(3)]], [['a', w(3000)], ['b', w(3000)], ['c', w(3000)]]]
        });
        assert.deepEqual(widths, [150, 150, 150], String(grid));
        assert.deepEqual(spans, [[3], [1, 1, 1]], String(grid));
    }
    // Spans alone, no widths
    assert.deepEqual((await layout({ rows: [[['a', span(2)]], [['b'], ['c']]] })).spans, [[2], [1, 1]]);
});

test('a span past the last column is cut back to it, and a bad one counts as 1', async () => {
    const grid = [3000, 3000];
    assert.deepEqual((await layout({ grid, rows: [[['a', span(9)]], [['b'], ['c']]] })).spans, [[2], [1, 1]]);
    for (const bad of ['x', '-3', '0', '']) {
        assert.deepEqual((await layout({ grid, rows: [[['a', span(bad)], ['b']]] })).spans, [[1, 1]], bad);
    }
    const { widths } = await layout({ rows: [[['a', span(100000)]]] });
    assert.ok(widths.length <= 63);
});

test('a short row keeps its cells in place, and unused grid columns are dropped', async () => {
    const grid = [3000, 3000, 3000];
    assert.deepEqual((await layout({ grid, rows: [[['a'], ['b'], ['c']], [['yalnız']]] })).spans, [[1, 1, 1], [1, 2]]);
    // Its own width shows how far the last cell reaches
    assert.deepEqual((await layout({ grid, rows: [[['a', w(3000)], ['b', w(3000)], ['c', w(3000)]], [['sol', w(3000)], ['sağ', w(6000)]]] })).spans,
        [[1, 1, 1], [1, 2]]);
    assert.deepEqual((await layout({ grid: [2000, 2000, 2000, 2000], rows: [[['a'], ['b']]] })).widths, [100, 100]);
    // A row without cells is nothing
    assert.deepEqual((await layout({ grid, rows: [[['a'], ['b'], ['c']], [], [['d'], ['e'], ['f']]] })).spans, [[1, 1, 1], [1, 1, 1]]);
});

test('the cells\' widths win over a placeholder grid, not over one Word laid out', async () => {
    const rows = [[['a', w(900)], ['b', w(6300)], ['c', w(1800)]]];
    // docx.js writes 100 twips a column
    near((await layout({ grid: [100, 100, 100], rows })).widths, [45, 315, 90]);
    near((await layout({ grid: [3000, 3000, 3000], rows })).widths, [45, 315, 90]);
    near((await layout({ grid: [2000, 4000, 3000], rows, tblPr: '<w:tblLayout w:type="fixed"/>' })).widths, [45, 315, 90]);
    near((await layout({ grid: [2000, 4000, 3000], rows })).widths, [100, 200, 150]);
    // Percentages, in fiftieths, with a sign, and with the sign left out
    for (const [a, b] of [['500', '4500'], ['10%', '90%'], ['10', '90']]) {
        near((await layout({ grid: [100, 100], rows: [[['a', w(a, 'pct')], ['b', w(b, 'pct')]]] }, { sectPr })).widths, [45, 406]);
    }
});

test('cells that ask for a narrower table than an equal or token grid get it', async () => {
    const equal = (n, width) => [Array.from({ length: n }, (_, i) => [String(i), width ? w(width) : ''])];
    const auto = '<w:tblW w:w="0" w:type="auto"/>';
    // python-docx writes equal columns as wide as the page, docx.js 100 twips each
    for (const grid of [[4513, 4513], [100, 100]]) {
        const { widths, findings } = await layout({ tblPr: auto, grid, rows: equal(2, 1440) }, { sectPr });
        assert.deepEqual(widths, [72, 72], String(grid));
        assert.deepEqual(findings, ['tableWidth'], String(grid));
    }
    assert.deepEqual((await layout({ grid: [100], rows: equal(1, 4000) }, { sectPr })).widths, [200]);
    // Boxes for one letter each, which the cells ask for too, are no placeholder
    const boxes = await layout({ grid: Array(26).fill(170), rows: equal(26, 170) }, { sectPr });
    assert.ok(boxes.widths.every(width => width === 9), String(boxes.widths));
    assert.deepEqual(boxes.findings, ['tableWidth']);
    // Without widths of their own there is only the placeholder: the table takes the page
    near((await layout({ grid: [100, 100], rows: equal(2) }, { sectPr })).widths, [226, 226]);
});

test('a table\'s own width holds when its cells ask for less or more', async () => {
    const tblPr = '<w:tblW w:w="9000" w:type="dxa"/>';
    near((await layout({ tblPr, grid: [4500, 4500], rows: [[['a', w(1500)], ['b', w(1500)]]] })).widths, [225, 225]);
    near((await layout({ tblPr, grid: [3000, 3000, 3000], rows: [[['a', w(500)], ['b', w(2500)], ['c', w(1500)]]] })).widths, [50, 250, 150]);
    // One narrower than its columns could be says nothing
    near((await layout({ tblPr: '<w:tblW w:w="100" w:type="dxa"/>', grid: [4500, 4500], rows: [[['a', w(1500)], ['b', w(3000)]]] })).widths, [75, 150]);
});

test('a narrow table keeps its width and is reported, a full one isn\'t', async () => {
    const rows = [[['a'], ['b']]];
    const narrow = await layout({ grid: [1200, 1200], rows }, { sectPr });
    assert.deepEqual(narrow.widths, [60, 60]);
    assert.deepEqual(narrow.findings, ['tableWidth']);
    const full = await layout({ grid: [4513, 4513], rows }, { sectPr });
    near(full.widths, [226, 226]);
    assert.deepEqual(full.findings, []);
    // Half the text width
    const half = await layout({ tblPr: '<w:tblW w:w="2500" w:type="pct"/>', grid: [4513, 4513], rows }, { sectPr });
    near(half.widths, [113, 113]);
    assert.deepEqual(half.findings, ['tableWidth']);
    // Wider than the text: scaled to it
    near((await layout({ grid: [9000, 18000], rows }, { sectPr })).widths, [150, 301]);
});

test('a nested table is measured against its cell', async () => {
    const inner = width => table({ grid: [width], rows: [[['iç']]] }) + '<w:p/>';
    const outer = width => table({ grid: [4513, 4513], rows: [[['dış', '', inner(width)], ['b']]] });
    const summaries = async width => findingSummaries((await convertBody(outer(width), { sectPr })).parsed.findings).map(({ code }) => code);
    assert.deepEqual(await summaries(4200), []);
    assert.deepEqual(await summaries(1000), ['tableWidth']);
});

test('a sliver of a column with text of its own is widened, an empty one stays', async () => {
    const grid = [6, 4530, 4536];
    near((await layout({ grid, rows: [[['1'], ['b'], ['c']]] })).widths, [14, 225, 212]);
    near((await layout({ grid, rows: [[['a', span(2)], ['c']], [[''], ['b'], ['c']]] })).widths, [1, 225, 226]);
});

test('a row with more cells than a call takes arguments is written', async () => {
    const { DocxParser, UdfGenerator } = loadConverter();
    const count = 130000;
    // The texts share one parsed paragraph, so that the test takes seconds, not a minute
    const paragraph = { type: 'paragraph', runs: [{ text: 'x', fontSize: 12 }], alignment: 'left' };
    const cells = Array.from({ length: count }, () => ({ type: 'cell', colspan: 1, vAlign: 'top', paragraphs: [paragraph], blocks: [paragraph] }));
    const widths = Array(count).fill(1);
    const row = { type: 'row', cells, gridBefore: 0, gridAfter: 0 };
    new DocxParser().widenTextSlivers({ rows: [row] }, widths, [cells.map(() => [{ textContent: 'x' }])]);
    assert.equal(widths.length, count);
    const generator = new UdfGenerator();
    const element = generator.tableElement({ type: 'table', border: 'borderNone', columnWidths: widths, rows: [row] });
    assert.equal(element.split('</cell>').length - 1, count);
});
