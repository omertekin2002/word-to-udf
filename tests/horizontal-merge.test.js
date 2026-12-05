/**
 * Word's legacy horizontal merge (w:tcPr/w:hMerge): a cell with w:val="restart" and the cells
 * right after it with w:hMerge (w:val missing or "continue") are one cell, as generators built
 * on Apache POI still write merges. The converter writes them as one <cell colspan>, exactly as
 * it writes the same merge made with w:gridSpan.
 */

const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, findingSummaries } = require('./helpers');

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
const RESTART = '<w:hMerge w:val="restart"/>';
const CONTINUE = '<w:hMerge/>';
const span = n => `<w:gridSpan w:val="${n}"/>`;
const shd = fill => `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
const tcBorders = inner => `<w:tcBorders>${inner}</w:tcBorders>`;
const edge = (name, val, sz = 4) => `<w:${name} w:val="${val}" w:sz="${sz}" w:space="0" w:color="auto"/>`;

/** The written <table> element's markup and the document's text */
async function written(bodyXml, options) {
    const result = await convertBody(bodyXml, options);
    return { table: result.doc.querySelector('elements > table').outerHTML, content: result.content, result };
}

/** Assert that two bodies are written identically: the same table, text and findings */
async function assertSameOutput(hMergeBody, gridSpanBody, options) {
    const merged = await written(hMergeBody, options);
    const spanned = await written(gridSpanBody, options);
    assert.equal(merged.table, spanned.table);
    assert.equal(merged.content, spanned.content);
    assert.equal(merged.result.xml, spanned.result.xml);
    assert.deepEqual(findingSummaries(merged.result.parsed.findings), findingSummaries(spanned.result.parsed.findings));
    return merged;
}

// The issue's reproduction: a 3-column table whose first row is restart + continue + a normal cell
const reproduction = ({ first = RESTART, second = CONTINUE } = {}) => table({
    tblPr: borders('single'),
    grid: [2000, 2000, 2000],
    rows: [
        { cells: [[p(r('Birleşik')), first + '<w:vAlign w:val="center"/>' + shd('FFFF00')], [empty, second], [p(r('Sağ'))]] },
        { cells: [[p(r('A'))], [p(r('B'))], [p(r('C'))]] }
    ]
});
const reproductionSpan = () => table({
    tblPr: borders('single'),
    grid: [2000, 2000, 2000],
    rows: [
        { cells: [[p(r('Birleşik')), span(2) + '<w:vAlign w:val="center"/>' + shd('FFFF00')], [p(r('Sağ'))]] },
        { cells: [[p(r('A'))], [p(r('B'))], [p(r('C'))]] }
    ]
});

test("the issue's reproduction is written as one colspan=\"2\" cell, identical to the w:gridSpan table", async () => {
    const { table: markup, result } = await assertSameOutput(reproduction(), reproductionSpan());
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
    const row = result.doc.querySelector('elements > table > row');
    assert.deepEqual([...row.children].map(cell => cell.getAttribute('colspan')), ['2', null]);
    assert.match(markup, /fillColor/);
});

test('a continuation with w:val="continue" joins as one with no w:val does', async () => {
    await assertSameOutput(reproduction({ second: '<w:hMerge w:val="continue"/>' }), reproductionSpan());
});

test('a restart cell with w:gridSpan plus a continuation spans the sum of their columns', async () => {
    const grid = [1500, 1500, 1500, 1500];
    const last = [[p(r('D1'))]];
    const merged = table({ tblPr: borders('single'), grid, rows: [
        { cells: [[p(r('Üç sütun')), RESTART + span(2)], [empty, CONTINUE], ...last] },
        { cells: [[p(r('A'))], [p(r('B'))], [p(r('C'))], [p(r('D'))]] }
    ] });
    const spanned = table({ tblPr: borders('single'), grid, rows: [
        { cells: [[p(r('Üç sütun')), span(3)], ...last] },
        { cells: [[p(r('A'))], [p(r('B'))], [p(r('C'))], [p(r('D'))]] }
    ] });
    const { result } = await assertSameOutput(merged, spanned);
    const row = result.doc.querySelector('elements > table > row');
    assert.deepEqual([...row.children].map(cell => cell.getAttribute('colspan')), ['3', null]);
});

test('a run of three cells merges into one, and two merges in one row both join', async () => {
    const grid = [1000, 1000, 1000, 1000, 1000, 1000, 1000];
    const bottom = { cells: grid.map((w, i) => [p(r(`X${i}`))]) };
    const merged = table({ tblPr: borders('single'), grid, rows: [
        { cells: [
            [p(r('Üçlü')), RESTART], [empty, CONTINUE], [empty, CONTINUE],
            [p(r('Tek'))],
            [p(r('İkili')), RESTART], [empty, CONTINUE],
            [p(r('Yeni')), RESTART]
        ] },
        bottom
    ] });
    const spanned = table({ tblPr: borders('single'), grid, rows: [
        { cells: [[p(r('Üçlü')), span(3)], [p(r('Tek'))], [p(r('İkili')), span(2)], [p(r('Yeni'))]] },
        bottom
    ] });
    const { result } = await assertSameOutput(merged, spanned);
    const row = result.doc.querySelector('elements > table > row');
    assert.deepEqual([...row.children].map(cell => cell.getAttribute('colspan')), ['3', null, '2', null]);
});

test('merged cells line up with vertical merges in the same and neighbouring rows', async () => {
    const grid = [2000, 2000, 2000];
    const merged = table({ tblPr: borders('single'), grid, rows: [
        { cells: [[p(r('Dikey ve yatay')), RESTART + '<w:vMerge w:val="restart"/>'], [empty, CONTINUE + '<w:vMerge w:val="restart"/>'], [p(r('Sağ'))]] },
        { cells: [[empty, RESTART + '<w:vMerge/>'], [empty, CONTINUE + '<w:vMerge/>'], [p(r('Sağ 2')), '<w:vMerge w:val="restart"/>']] },
        { cells: [[p(r('Alt sol'))], [p(r('Alt orta')), RESTART], [empty, CONTINUE + '<w:vMerge/>']] }
    ] });
    const spanned = table({ tblPr: borders('single'), grid, rows: [
        { cells: [[p(r('Dikey ve yatay')), span(2) + '<w:vMerge w:val="restart"/>'], [p(r('Sağ'))]] },
        { cells: [[empty, span(2) + '<w:vMerge/>'], [p(r('Sağ 2')), '<w:vMerge w:val="restart"/>']] },
        { cells: [[p(r('Alt sol'))], [p(r('Alt orta')), span(2)]] }
    ] });
    await assertSameOutput(merged, spanned);
});

test('merged cells sit in the right grid columns after w:gridBefore and before w:gridAfter', async () => {
    const grid = [1500, 1500, 1500, 1500];
    const top = { cells: grid.map((w, i) => [p(r(`Üst ${i}`))]) };
    const merged = table({ tblPr: borders('single'), grid, rows: [
        top,
        { trPr: '<w:gridBefore w:val="1"/><w:gridAfter w:val="1"/>', cells: [[p(r('Orta')), RESTART], [empty, CONTINUE]] },
        { trPr: '<w:gridBefore w:val="2"/>', cells: [[p(r('İmza')), RESTART], [empty, CONTINUE]] }
    ] });
    const spanned = table({ tblPr: borders('single'), grid, rows: [
        top,
        { trPr: '<w:gridBefore w:val="1"/><w:gridAfter w:val="1"/>', cells: [[p(r('Orta')), span(2)]] },
        { trPr: '<w:gridBefore w:val="2"/>', cells: [[p(r('İmza')), span(2)]] }
    ] });
    await assertSameOutput(merged, spanned);
});

test('table style first and last column and column banding treat a merged cell as the w:gridSpan cell', async () => {
    const tableStyle = (id, conditional, basedOn = 'TableNormal') =>
        `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/>` +
        `${basedOn ? `<w:basedOn w:val="${basedOn}"/>` : ''}${conditional}</w:style>`;
    const tblStylePr = (type, fill) => `<w:tblStylePr w:type="${type}"><w:rPr><w:b/></w:rPr><w:tcPr>${shd(fill)}</w:tcPr></w:tblStylePr>`;
    const styles = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
        tableStyle('TableNormal', '', '').replace('w:type="table"', 'w:type="table" w:default="1"') +
        tableStyle('Bands', tblStylePr('firstCol', 'FF0000') + tblStylePr('lastCol', '00FF00') +
            tblStylePr('band1Vert', 'DDDDDD') + tblStylePr('band2Vert', '999999'));
    const tblPr = '<w:tblStyle w:val="Bands"/><w:tblLook w:firstRow="0" w:lastRow="0" w:firstColumn="1" w:lastColumn="1" w:noHBand="1" w:noVBand="0"/>';
    const grid = [1000, 1000, 1000, 1000, 1000, 1000];
    const bottom = { cells: grid.map((w, i) => [p(r(`Alt ${i}`))]) };
    const merged = table({ tblPr, grid, rows: [
        { cells: [[p(r('İlk')), RESTART], [empty, CONTINUE], [p(r('Bant'))], [p(r('Bant 2')), RESTART], [empty, CONTINUE], [p(r('Son'))]] },
        { cells: [[p(r('A'))], [p(r('B')), RESTART], [empty, CONTINUE], [p(r('C'))], [p(r('Son 2')), RESTART], [empty, CONTINUE]] },
        bottom
    ] });
    const spanned = table({ tblPr, grid, rows: [
        { cells: [[p(r('İlk')), span(2)], [p(r('Bant'))], [p(r('Bant 2')), span(2)], [p(r('Son'))]] },
        { cells: [[p(r('A'))], [p(r('B')), span(2)], [p(r('C'))], [p(r('Son 2')), span(2)]] },
        bottom
    ] });
    await assertSameOutput(merged, spanned, { styles });
});

test("a merged cell's edges are its first w:tc's, its right edge its last w:tc's (w:tcBorders)", async () => {
    const grid = [2000, 2000, 2000];
    const bottom = { cells: [[p(r('A'))], [p(r('B'))], [p(r('C'))]] };
    const own = tcBorders(edge('top', 'double', 12) + edge('left', 'single', 18) + edge('right', 'nil'));
    const last = tcBorders(edge('right', 'dashed', 8) + edge('top', 'nil'));
    const merged = table({ tblPr: borders('single'), grid, rows: [
        { cells: [[p(r('Kenarlı')), RESTART + own], [empty, CONTINUE + last], [p(r('Sağ'))]] },
        bottom
    ] });
    const spanned = table({ tblPr: borders('single'), grid, rows: [
        { cells: [[p(r('Kenarlı')), span(2) + tcBorders(edge('top', 'double', 12) + edge('left', 'single', 18) +
            edge('right', 'dashed', 8))], [p(r('Sağ'))]] },
        bottom
    ] });
    await assertSameOutput(merged, spanned);

    // A last w:tc that sets no right edge leaves the table's: the first's own right isn't used
    const mergedPlain = table({ tblPr: borders('single'), grid, rows: [
        { cells: [[p(r('Kenarlı')), RESTART + own], [empty, CONTINUE], [p(r('Sağ'))]] },
        bottom
    ] });
    const spannedPlain = table({ tblPr: borders('single'), grid, rows: [
        { cells: [[p(r('Kenarlı')), span(2) + tcBorders(edge('top', 'double', 12) + edge('left', 'single', 18))], [p(r('Sağ'))]] },
        bottom
    ] });
    await assertSameOutput(mergedPlain, spannedPlain);
});

test("text in a continuation cell is kept, after the first cell's paragraphs", async () => {
    const grid = [2000, 2000, 2000];
    const merged = table({ grid, rows: [
        { cells: [[p(r('Birinci')) + p(r('İkinci')), RESTART], [p(r('Devam')), CONTINUE], [p(r('Sağ'))]] }
    ] });
    const spanned = table({ grid, rows: [
        { cells: [[p(r('Birinci')) + p(r('İkinci')) + p(r('Devam')), span(2)], [p(r('Sağ'))]] }
    ] });
    const { result } = await assertSameOutput(merged, spanned);
    const cell = result.doc.querySelector('elements > table > row > cell');
    assert.equal(cell.querySelectorAll(':scope > paragraph').length, 3);
});

test('an orphan continuation and tables without w:hMerge are written as before', async () => {
    const grid = [2000, 2000, 2000];
    const rows = second => [
        { cells: [[p(r('A'))], [p(r('B')), second], [p(r('C'))]] },
        { cells: [[p(r('D')), CONTINUE], [p(r('E'))], [p(r('F'))]] }
    ];
    // Without a restart before it, a continuation is an ordinary cell, as is the restart with
    // no continuation after it
    const merged = table({ tblPr: borders('single'), grid, rows: rows(RESTART) });
    const plain = table({ tblPr: borders('single'), grid, rows: rows('').map(row => ({
        cells: row.cells.map(([content, tcPr]) => [content, tcPr === CONTINUE ? '' : tcPr])
    })) });
    const { result } = await assertSameOutput(merged, plain);
    for (const row of result.doc.querySelectorAll('elements > table > row')) {
        assert.equal(row.children.length, 3);
    }
});

test('findings in a merged row stay located at their w:tc position', async () => {
    const shading = '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>';
    const grid = [2000, 2000, 2000, 2000];
    const { result } = await written(table({ grid, rows: [
        { cells: [
            [p(r('İlk'), shading), RESTART],
            [p(r('Devam'), shading), CONTINUE],
            [p(r('Üçüncü'), shading)],
            [p(r('Dördüncü'), shading)]
        ] }
    ] }));
    const findings = JSON.parse(JSON.stringify(result.parsed.findings));
    assert.deepEqual(findings.map(f => [f.code, f.occurrences.map(o => [o.example, o.location.cell])]), [
        ['paragraphShading', [['İlk', 1], ['Devam', 2], ['Üçüncü', 3], ['Dördüncü', 4]]]
    ]);
});
