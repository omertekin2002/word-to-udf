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
        // A row too low for its text hides it, so it isn't quoted
        assert.deepEqual(examples(parsed, 'rowHeights'), reported ? [name === 'tam 1' ? '' : name] : [], name);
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

test('text an exact row height hides in Word is reported as clippedText, and not quoted by either note', async () => {
    const line = '<w:spacing w:line="480" w:lineRule="auto"/>';
    const one = (trPr, cell) => table({ rows: [{ trPr, cells: [cell] }] });
    const wide = 'Davacı vekili olarak duruşma gününün bildirilmesini talep ederiz.';
    for (const [name, xml] of [
        ['a row of 1 pt', oneCell(height(20, 'exact'), 'GİZLİ')],
        ['a row of 0.2 cm, with only the tips of its letters', oneCell(height(113, 'exact'), 'GİZLİ')],
        ['a line below the edge', one(height(300, 'exact'), p(r('Görünen')) + p(r('İkinci')) + p(r('GİZLİ')))],
        ['a line cut at its top', one(height(300, 'exact'), p(r('Görünen')) + p(r('GİZLİ')))],
        ['a wrapped line', one(height(300, 'exact'), p(r(wide)))],
        ['pushed out by the space above', one(height(400, 'exact'), p(r('GİZLİ'), '<w:spacing w:before="600"/>'))],
        ['pushed out by the cell margin', one(height(400, 'exact'), `<w:tcPr><w:tcMar><w:top w:w="400" w:type="dxa"/></w:tcMar></w:tcPr>${p(r('GİZLİ'))}`)],
        ['a nested table', one(height(300, 'exact'), table({ rows: [[p(r('Görünen'))], [p(r('GİZLİ'))]] }) + p(''))]
    ]) {
        const { content, parsed } = await convertBody(p(r('Önce')) + xml);
        assert.deepEqual(finding(parsed, 'clippedText'), { code: 'clippedText', count: 1, examples: [],
            occurrences: [{ example: '', location: { kind: 'cell', table: 1, row: 1, cell: 1 } }] }, name);
        assert.deepEqual(finding(parsed, 'rowHeights').examples, [], name);
        // The place is only estimated, so the text stays
        assert.match(content, name === 'a wrapped line' ? /talep ederiz/ : /GİZLİ/, name);
    }

    // Located at the cell itself; the rows below are quoted as before
    const { parsed } = await convertBody(table({ rows: [
        { trPr: height(300, 'exact'), cells: [p(r('Açık')), p(r('Açık')) + p(r('GİZLİ'))] },
        { trPr: height(300, 'exact'), cells: [p(r('Kira')), p(r('Harç'))] }
    ] }));
    assert.deepEqual(occurrences(parsed, 'clippedText'), [{ example: '', location: { kind: 'cell', table: 1, row: 1, cell: 2 } }]);
    assert.deepEqual(examples(parsed, 'rowHeights'), ['', 'Kira']);

    const plainRow = await convertBody(one(height(600, 'exact'), p(r('Kira'), line)));
    assert.equal(finding(plainRow.parsed, 'clippedText'), undefined);
});

test('exact rows that show their text, spacer rows and rows that grow give no clippedText note', async () => {
    const one = (trPr, cell) => table({ rows: [{ trPr, cells: [cell] }] });
    const two = p(r('Birinci')) + p(r('İkinci'));
    const merged = (first, second) => table({ rows: [
        { trPr: first, cells: [`<w:tcPr><w:vMerge w:val="restart"/></w:tcPr>${two}`, p(r('a'))] },
        { trPr: second, cells: [`<w:tcPr><w:vMerge/></w:tcPr>${p('')}`, p(r('b'))] }
    ] });
    for (const [name, xml] of [
        ['a little lower than its line', oneCell(height(200, 'exact'))],
        ['an empty spacer', one(height(20, 'exact'), p(''))],
        ['a spacer of blanks', one(height(20, 'exact'), p(r('   ')) + p(''))],
        ['at least', oneCell(height(20, 'atLeast'))],
        ['tiny text in a tiny row', one(height(40, 'exact'), p('<w:r><w:rPr><w:sz w:val="4"/></w:rPr><w:t>a</w:t></w:r>'))],
        ['merged over exact rows', merged(height(300, 'exact'), height(300, 'exact'))],
        ['merged with a row that grows', merged(height(300, 'exact'), '')],
        ['vertical text', one(height(300, 'exact'), `<w:tcPr><w:textDirection w:val="btLr"/></w:tcPr>${two}`)]
    ]) {
        const { parsed } = await convertBody(xml);
        assert.equal(finding(parsed, 'clippedText'), undefined, name);
    }
    const low = await convertBody(merged(height(160, 'exact'), height(160, 'exact')));
    assert.deepEqual(occurrences(low.parsed, 'clippedText'), [{ example: '', location: { kind: 'cell', table: 1, row: 1, cell: 1 } }]);
});
