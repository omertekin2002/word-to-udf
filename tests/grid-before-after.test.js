/**
 * Rows that leave grid columns out before their first cell (w:trPr/w:gridBefore) or after their
 * last (w:gridAfter), as petitions do for signature and party blocks. The row's cells are written
 * in their own grid columns, after one empty placeholder cell for the columns left out before
 * them, and followed by one for those left out after them, so vertical merges and borders, which
 * are matched by grid column, join and separate the right cells.
 */

const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const empty = p('');
// A table: tblPr, grid column widths in twips, and rows, each { trPr, cells: [[content, tcPr]] }
const table = ({ tblPr = '', grid, rows }) => '<w:tbl>' +
    (tblPr ? `<w:tblPr>${tblPr}</w:tblPr>` : '') +
    `<w:tblGrid>${grid.map(w => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>` +
    rows.map(({ trPr = '', cells }) => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}` +
        cells.map(([content, tcPr = '']) => `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ''}${content}</w:tc>`).join('') +
        '</w:tr>').join('') +
    '</w:tbl>';
const borders = val => '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map(edge => `<w:${edge} w:val="${val}" w:sz="4" w:space="0" w:color="auto"/>`).join('') + '</w:tblBorders>';
const before = n => `<w:gridBefore w:val="${n}"/>`;
const after = n => `<w:gridAfter w:val="${n}"/>`;
const span = n => `<w:gridSpan w:val="${n}"/>`;

// The issue's reproduction: a 2-column grid of 3000 twips each, all borders single
const reproduction = ({ tblPr = borders('single'), extra = '' } = {}) => table({
    tblPr,
    grid: [3000, 3000],
    rows: [
        { cells: [[p(r('Sol üst'))], [p(r('Sağ üst'))]] },
        { trPr: before(1), cells: [[p(r('İmza') + extra)]] },
        { cells: [[p(r('Sol alt'))], [p(r('Birleşik')), '<w:vMerge w:val="restart"/>']] },
        { trPr: before(1), cells: [[empty, '<w:vMerge/>']] },
        { trPr: after(1), cells: [[p(r('Yalnız sol'))]] }
    ]
});

const ATTRIBUTES = ['colspan', 'border', 'borderSpec'];
// Each row of a <table>: its cells' attributes (those set of ATTRIBUTES) and text
const rowsOf = (tableEl, content) => [...tableEl.children].map(row => [...row.children].map(cell => {
    const attrs = {};
    for (const name of ATTRIBUTES) {
        if (cell.hasAttribute(name)) attrs[name] = cell.getAttribute(name);
    }
    const text = [...cell.querySelectorAll(':scope > paragraph > content')].map(run => textOf(run, content)).join('');
    return { ...attrs, text };
}));
const columnsOf = tableEl => [...tableEl.children].map(row =>
    [...row.children].reduce((sum, cell) => sum + Number(cell.getAttribute('colspan') || 1), 0));
const GAP = { border: 'borderNone', text: '' };

// What the reproduction writes in a bordered table
const REPRODUCTION_ROWS = [
    [{ text: 'Sol üst' }, { text: 'Sağ üst' }],
    [GAP, { text: 'İmza' }],
    [{ text: 'Sol alt' }, { borderSpec: '11', text: 'Birleşik' }],
    [GAP, { borderSpec: '14', text: '' }],
    [{ text: 'Yalnız sol' }, GAP]
];

test("the issue's reproduction writes each row's cells in their own grid columns, with placeholders for the gaps", async () => {
    const { doc, content, xml, parsed } = await convertBody(reproduction());
    assert.deepEqual(findingSummaries(parsed.findings), []);

    const tableEl = doc.querySelector('elements > table');
    assert.equal(tableEl.getAttribute('columnCount'), '2');
    assert.equal(tableEl.getAttribute('border'), 'borderCell');
    assert.deepEqual(rowsOf(tableEl, content), REPRODUCTION_ROWS);
    // Every row's colspans add up to columnCount
    assert.deepEqual(columnsOf(tableEl), [2, 2, 2, 2, 2]);
    // The placeholder is an empty cell, holding a paragraph that covers no characters
    assert.match(xml, /<row rowName="row2" rowType="dataRow"><cell border="borderNone"><paragraph [^>]*><content startOffset="\d+" length="0" [^>]*\/><\/paragraph><\/cell><cell>/);
});

test('placeholders add no text: the content is the cells\' text, the merge continuation no longer separate', async () => {
    const { content, parsed } = await convertBody(reproduction());
    // The parsed rows keep only their own cells; the gaps are row.gridBefore and row.gridAfter
    const rows = JSON.parse(JSON.stringify(parsed.elements.find(block => block.type === 'table').rows));
    assert.deepEqual(rows.map(row => [row.gridBefore, row.cells.length, row.gridAfter]),
        [[0, 2, 0], [1, 1, 0], [0, 2, 0], [1, 1, 0], [0, 1, 1]]);

    // The placeholders add no characters: the content is the cells' text alone
    assert.equal(content, 'Sol üstSağ üstİmzaSol altBirleşikYalnız sol');
    // Without gridBefore/gridAfter the continuation in row 4 sits in the left column, where it
    // joins nothing, so it is its own empty cell and adds its empty paragraph's text; that is the
    // only difference
    const without = await convertBody(reproduction().replace(/<w:trPr>.*?<\/w:trPr>/g, ''));
    assert.equal(without.content, 'Sol üstSağ üstİmzaSol altBirleşik Yalnız sol');
});

test('a finding in a cell of a gridBefore row is located at its w:tc position, placeholders not counted', async () => {
    const shading = '<w:pPr><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/></w:pPr>';
    const doc = reproduction().replace(p(r('İmza')), `<w:p>${shading}${r('İmza')}</w:p>`);
    const { parsed } = await convertBody(doc);
    const findings = JSON.parse(JSON.stringify(parsed.findings));
    assert.deepEqual(findings.map(f => [f.code, f.occurrences]), [
        ['paragraphShading', [{ example: 'İmza', location: { kind: 'cell', table: 1, row: 2, cell: 1 } }]]
    ]);
});

test('gridBefore="2" on a 3-column grid writes one placeholder with colspan="2"', async () => {
    const { doc, content } = await convertBody(table({
        tblPr: borders('single'),
        grid: [2000, 2000, 2000],
        rows: [
            { cells: [[p(r('A'))], [p(r('B'))], [p(r('C'))]] },
            { trPr: before(2), cells: [[p(r('Sağ'))]] },
            { trPr: after(2), cells: [[p(r('Sol'))]] }
        ]
    }));
    const tableEl = doc.querySelector('elements > table');
    assert.deepEqual(rowsOf(tableEl, content), [
        [{ text: 'A' }, { text: 'B' }, { text: 'C' }],
        [{ colspan: '2', ...GAP }, { text: 'Sağ' }],
        [{ text: 'Sol' }, { colspan: '2', ...GAP }]
    ]);
    assert.deepEqual(columnsOf(tableEl), [3, 3, 3]);
});

test('a gridBefore or gridAfter larger than the grid is clamped to the columns the cells leave free', async () => {
    const { doc, content } = await convertBody(table({
        tblPr: borders('single'),
        grid: [2000, 2000, 2000],
        rows: [
            { cells: [[p(r('A'))], [p(r('B'))], [p(r('C'))]] },
            // 1 cell: gridBefore 5 becomes 2, gridAfter has nothing left
            { trPr: before(5) + after(3), cells: [[p(r('Çok'))]] },
            // A cell spanning 2 columns: gridBefore 1, gridAfter 4 becomes 0
            { trPr: before(1) + after(4), cells: [[p(r('Geniş')), span(2)]] },
            // Cells already fill the grid
            { trPr: before(1) + after(1), cells: [[p(r('X'))], [p(r('Y'))], [p(r('Z'))]] },
            // No cells: the whole row is one placeholder
            { trPr: before(9), cells: [] }
        ]
    }));
    const tableEl = doc.querySelector('elements > table');
    assert.equal(tableEl.getAttribute('columnCount'), '3');
    assert.deepEqual(rowsOf(tableEl, content), [
        [{ text: 'A' }, { text: 'B' }, { text: 'C' }],
        [{ colspan: '2', ...GAP }, { text: 'Çok' }],
        [GAP, { colspan: '2', text: 'Geniş' }],
        [{ text: 'X' }, { text: 'Y' }, { text: 'Z' }],
        [{ colspan: '3', ...GAP }]
    ]);
    assert.deepEqual(columnsOf(tableEl), [3, 3, 3, 3, 3]);
});

test('without a w:tblGrid, huge gridBefore and gridAfter values are clamped to Word\'s 63 columns', async () => {
    const noGrid = table({
        grid: [],
        rows: [{ trPr: before(4294967295) + after(4294967295), cells: [[p(r('Tek'))]] }]
    }).replace('<w:tblGrid></w:tblGrid>', '');
    const { doc, content } = await convertBody(noGrid);
    const tableEl = doc.querySelector('elements > table');
    assert.equal(tableEl.getAttribute('columnCount'), '63');
    assert.deepEqual(rowsOf(tableEl, content), [[{ colspan: '62', ...GAP }, { text: 'Tek' }]]);
});

test('without a w:tblGrid, columnCount covers the widest row including later gridBefore and gridSpan', async () => {
    const noGrid = table({
        tblPr: borders('single'),
        grid: [],
        rows: [
            { cells: [[p(r('Üst'))]] },
            { trPr: before(1), cells: [[p(r('Alt'))]] },
            { trPr: before(1), cells: [[p(r('Geniş')), span(2)]] }
        ]
    }).replace('<w:tblGrid></w:tblGrid>', '');
    const { doc, content } = await convertBody(noGrid);
    const tableEl = doc.querySelector('elements > table');
    assert.equal(tableEl.getAttribute('columnCount'), '3');
    assert.deepEqual(columnsOf(tableEl), [3, 3, 3]);
    assert.deepEqual(rowsOf(tableEl, content), [
        [{ text: 'Üst' }, { ...GAP, colspan: '2' }],
        [GAP, { text: 'Alt' }, GAP],
        [GAP, { colspan: '2', text: 'Geniş' }]
    ]);

    // Without gridBefore/gridAfter too, the widest row counts, not the first one
    const plainRagged = table({
        grid: [],
        rows: [{ cells: [[p(r('Tek'))]] }, { cells: [[p(r('Sol'))], [p(r('Sağ'))]] }]
    }).replace('<w:tblGrid></w:tblGrid>', '');
    const raggedEl = (await convertBody(plainRagged)).doc.querySelector('elements > table');
    assert.equal(raggedEl.getAttribute('columnCount'), '2');
    assert.deepEqual(columnsOf(raggedEl), [2, 2]);
});

test('a table without w:gridBefore/w:gridAfter, or with them 0, writes exactly the same XML', async () => {
    const plain = reproduction().replace(/<w:trPr>.*?<\/w:trPr>/g, '');
    const zeros = plain.replace(/<w:tr>/g, `<w:tr><w:trPr>${before(0)}${after(0)}</w:trPr>`);
    assert.notEqual(zeros, plain);
    assert.equal((await convertBody(zeros)).xml, (await convertBody(plain)).xml);
});

test('a borderless table with gridBefore stays borderNone, its placeholders with no border attribute', async () => {
    const { doc, content } = await convertBody(reproduction({ tblPr: borders('nil') }));
    const tableEl = doc.querySelector('elements > table');
    assert.equal(tableEl.getAttribute('border'), 'borderNone');
    const noBorder = row => row.map(({ text }) => ({ text }));
    assert.deepEqual(rowsOf(tableEl, content), REPRODUCTION_ROWS.map(noBorder));
    assert.deepEqual(columnsOf(tableEl), [2, 2, 2, 2, 2]);
});

test('borders are shared by grid column: a cell after a gap meets the cell above it in the same column', async () => {
    // Only the left column's cell in row 1 has a thick bottom; row 2's cell is in the right column
    const thick = '<w:tcBorders><w:bottom w:val="single" w:sz="24" w:space="0" w:color="auto"/></w:tcBorders>';
    const { doc } = await convertBody(table({
        tblPr: borders('single'),
        grid: [3000, 3000],
        rows: [
            { cells: [[p(r('Kalın')), thick], [p(r('İnce'))]] },
            { trPr: before(1), cells: [[p(r('Alt'))]] }
        ]
    }));
    const [, lower] = doc.querySelectorAll('elements > table > row:nth-child(2) > cell');
    // Before the fix the cell was matched with the thick-bottomed left cell and took its line
    assert.equal(lower.getAttribute('borderWidth'), null);
});

test('works the same in a nested table', async () => {
    const outer = table({
        tblPr: borders('single'),
        grid: [7000],
        rows: [{ cells: [[p(r('Dış')) + reproduction() + p(r('Son'))]] }]
    });
    const { doc, content, parsed } = await convertBody(outer);
    assert.deepEqual(findingSummaries(parsed.findings), []);
    const inner = doc.querySelector('elements > table > row > cell > table');
    assert.equal(inner.getAttribute('columnCount'), '2');
    assert.deepEqual(rowsOf(inner, content), REPRODUCTION_ROWS);
    assert.deepEqual(columnsOf(inner), [2, 2, 2, 2, 2]);
});
