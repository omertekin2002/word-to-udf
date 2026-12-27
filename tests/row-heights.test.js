const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, findingSummaries, loadConverter } = require('./helpers');
const { petitions } = require('./fixtures/petitions');

// Row heights (w:trPr/w:trHeight, Word's Table Properties → Row → Specify height). The UDF's <row> is
// written without a height; the space the row's text leaves is written around the text of one cell
// (see table-cells.test.js), and a row with an exact height, or a minimum height of more than 1 cm, is
// reported as a rowHeights conversion note, located at its first cell.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
// A table of rows, each { trPr, cells } (a cell's content) or just its cells; one 1500-twip grid
// column per cell of the first row
const table = ({ tblPr = '', rows }) => {
    const rowsOf = rows.map(row => Array.isArray(row) ? { trPr: '', cells: row } : row);
    return '<w:tbl>' +
        (tblPr ? `<w:tblPr>${tblPr}</w:tblPr>` : '') +
        `<w:tblGrid>${rowsOf[0].cells.map(() => '<w:gridCol w:w="1500"/>').join('')}</w:tblGrid>` +
        rowsOf.map(({ trPr, cells }) => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}` +
            `${cells.map(content => `<w:tc>${content}</w:tc>`).join('')}</w:tr>`).join('') +
        '</w:tbl>';
};
const height = (val, rule) => `<w:trHeight${val === null ? '' : ` w:val="${val}"`}${rule ? ` w:hRule="${rule}"` : ''}/>`;
// The issue's reproduction: a one-cell table whose row has the given w:trPr
const oneCell = (trPr, text = 'İmza') => table({ rows: [{ trPr, cells: [p(r(text))] }] });

// The parser runs in its own realm; copy its values into this one so deepEqual can compare them
const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);
const occurrences = (parsed, code) => (finding(parsed, code) || { occurrences: [] }).occurrences;
const examples = (parsed, code) => occurrences(parsed, code).map(o => o.example);
const count = (parsed, code) => (finding(parsed, code) || { count: 0 }).count;

test('the issue\'s reproduction: an exact and an at-least 2 cm row each give one note, and the UDF keeps the space', async () => {
    const plainTable = await convertBody(p(r('Önce')) + oneCell('') + p(r('Sonra')));
    assert.deepEqual(findingSummaries(plainTable.parsed.findings), []);
    assert.match(plainTable.xml, /<row rowName="row1" rowType="dataRow">/);

    for (const trPr of [height(1134, 'exact'), height(1134), height(1134, 'atLeast')]) {
        const { xml, parsed } = await convertBody(p(r('Önce')) + oneCell(trPr) + p(r('Sonra')));
        assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'rowHeights', count: 1, examples: ['İmza'] }], trPr);
        assert.deepEqual(occurrences(parsed, 'rowHeights'),
            [{ example: 'İmza', location: { kind: 'cell', table: 1, row: 1, cell: 1 } }], trPr);
        // Only the space under the text differs
        assert.match(xml, / SpaceBelow="42\.3"/, trPr);
        assert.equal(xml.replace(/ SpaceBelow="42\.3"/, ''), plainTable.xml, trPr);
        assert.doesNotMatch(xml, /height=/, trPr);
    }
});

test('any exact height above 0 is reported; an at-least height only above 567 twips (1 cm)', async () => {
    const rows = [
        ['tam 1', height(1, 'exact'), true],
        ['tam 300', height(300, 'exact'), true],
        ['tam 2cm', height('2cm', 'exact'), true],
        ['en az 568', height(568, 'atLeast'), true],
        ['kuralsız 568', height(568), true],
        ['en az 3cm', height('3cm'), true],
        ['en az 567', height(567, 'atLeast'), false],
        ['kuralsız 567', height(567), false],
        ['kuralsız 400', height(400), false],
        ['en az 0.5cm', height('0.5cm'), false]
    ];
    for (const [name, trPr, reported] of rows) {
        const { parsed } = await convertBody(oneCell(trPr, name));
        assert.deepEqual(examples(parsed, 'rowHeights'), reported ? [name] : [], name);
    }
    // All in one document: one count per row (occurrences keep the first 5)
    const { parsed } = await convertBody(rows.map(([name, trPr]) => oneCell(trPr, name)).join(p(r('-'))));
    assert.equal(count(parsed, 'rowHeights'), 6);
});

test('auto, a 0, missing or malformed w:val and rows with no w:trHeight give no note', async () => {
    const rows = [
        height(1134, 'auto'),
        height(0, 'exact'),
        height(0),
        height(null, 'exact'),
        height(null),
        height('yarım', 'exact'),
        height(-1134, 'exact'),
        '<w:cantSplit/><w:tblHeader/>',
        ''
    ];
    const { parsed } = await convertBody(rows.map((trPr, i) => oneCell(trPr, `Satır ${i}`)).join(p(r('-'))));
    assert.equal(finding(parsed, 'rowHeights'), undefined);
});

test('each qualifying row counts once, at its first cell, with the row\'s first non-empty text', async () => {
    const { parsed } = await convertBody(p(r('DAVALILAR')) + table({
        rows: [
            [p(r('Başlık')), p(r('Tutar'))],
            { trPr: height(1134, 'exact'), cells: [p(''), p(r('Davacı vekili'))] },
            { trPr: height(400), cells: [p(r('Kısa')), p(r('x'))] },
            { trPr: height(1701), cells: [p(r('Kaşe')), p(r('Harç'))] }
        ]
    }));
    assert.equal(count(parsed, 'rowHeights'), 2);
    assert.deepEqual(occurrences(parsed, 'rowHeights'), [
        { example: 'Davacı vekili', location: { kind: 'cell', table: 1, row: 2, cell: 1, heading: 'DAVALILAR' } },
        { example: 'Kaşe', location: { kind: 'cell', table: 1, row: 4, cell: 1, heading: 'DAVALILAR' } }
    ]);
});

test('a deleted row gives no note, and kept rows keep Word\'s row numbers', async () => {
    const DEL = '<w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/>';
    const { parsed } = await convertBody(table({
        rows: [
            { trPr: height(1134, 'exact') + DEL, cells: [p(r('Silinen'))] },
            { trPr: height(1134, 'exact'), cells: [p(r('Kalan'))] }
        ]
    }));
    assert.deepEqual(occurrences(parsed, 'rowHeights'),
        [{ example: 'Kalan', location: { kind: 'cell', table: 1, row: 2, cell: 1 } }]);
});

test('a row of a nested table written as a table is reported at the cell that holds it; a flattened table\'s rows aren\'t', async () => {
    const nested = table({ rows: [{ trPr: height(1134, 'exact'), cells: [p(r('İç imza'))] }] });
    const { parsed } = await convertBody(table({ rows: [[p(r('Dış')), p('') + nested]] }));
    assert.deepEqual(occurrences(parsed, 'rowHeights'),
        [{ example: 'İç imza', location: { kind: 'cell', table: 1, row: 1, cell: 2 } }]);

    // Four levels: the innermost is flattened into its cell (nestedTables)
    const deep = table({ rows: [[table({ rows: [[table({ rows: [[oneCell(height(1134, 'exact'), 'Düzleşen')]] })]] })]] });
    const flattened = await convertBody(deep);
    assert.equal(finding(flattened.parsed, 'rowHeights'), undefined);
    assert.deepEqual(examples(flattened.parsed, 'nestedTables'), ['Düzleşen']);
});

test('rows as tall as their text are written the same with and without row heights', async () => {
    const body = (exact, atLeast) => p(r('Önce')) + table({
        rows: [
            { trPr: exact, cells: [p(r('İmza')), p(r('Kaşe'))] },
            { trPr: atLeast, cells: [p(r('Harç')), p(r('500 TL'))] }
        ]
    }) + p(r('Sonra'));
    const without = await convertBody(body('', ''));
    const withHeights = await convertBody(body(height(300, 'exact'), height(300)));
    assert.equal(count(withHeights.parsed, 'rowHeights'), 1);
    assert.equal(withHeights.xml, without.xml);
});

test('the petition fixtures give no rowHeights note', async () => {
    for (const petition of petitions) {
        const { DocxParser } = loadConverter();
        const parsed = await new DocxParser().parse(await petition.build());
        assert.ok(!plain(parsed.findings).some(f => f.code === 'rowHeights'), petition.name);
    }
});
