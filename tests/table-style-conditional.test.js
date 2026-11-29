const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, findingSummaries, loadConverter } = require('./helpers');
const { petitions } = require('./fixtures/petitions');

// A table style's conditional formatting (w:tblStylePr: header row, first and last column, banded
// rows, corner cells) isn't applied to the converted cells. A table it applies to, given the
// table's w:tblLook, is reported as a tableStyleConditional conversion note; the UDF is unchanged.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
// A table: tblPr and rows of cells, each cell's text; one 1500-twip grid column per cell of the first row
const table = ({ tblPr = '', rows }) => '<w:tbl>' +
    (tblPr ? `<w:tblPr>${tblPr}</w:tblPr>` : '') +
    `<w:tblGrid>${rows[0].map(() => '<w:gridCol w:w="1500"/>').join('')}</w:tblGrid>` +
    rows.map(cells => `<w:tr>${cells.map(content => `<w:tc>${content}</w:tc>`).join('')}</w:tr>`).join('') +
    '</w:tbl>';
const textRows = rows => rows.map(cells => cells.map(text => p(r(text))));
const tableStyle = (id, { basedOn = '', isDefault = false, conditional = '' } = {}) =>
    `<w:style w:type="table"${isDefault ? ' w:default="1"' : ''} w:styleId="${id}"><w:name w:val="${id}"/>` +
    `${basedOn ? `<w:basedOn w:val="${basedOn}"/>` : ''}${conditional}</w:style>`;
const tblStylePr = (type, inner) => `<w:tblStylePr w:type="${type}">${inner}</w:tblStylePr>`;
const shading = fill => `<w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="${fill}"/></w:tcPr>`;
const style = id => `<w:tblStyle w:val="${id}"/>`;
const look = attributes => `<w:tblLook ${attributes}/>`;
// Word's look for a new table: header row and first column on, horizontal banding on
const WORD_LOOK = look('w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"');

const NORMAL_TABLE = tableStyle('TableNormal', { isDefault: true });
const FIRST_ROW = tblStylePr('firstRow', `<w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr>${shading('4472C4')}`);
const BAND1 = tblStylePr('band1Horz', shading('D9E2F3'));
const GRID_TABLE_4 = tableStyle('GridTable4-Accent1', { basedOn: 'TableNormal', conditional: FIRST_ROW + BAND1 });
// The issue's reproduction
const STYLES = NORMAL_TABLE + GRID_TABLE_4;
const reproduction = tblPr => table({ tblPr, rows: textRows([['Alacakli', 'Tutar'], ['Ali', '1.000 TL']]) });

// The parser runs in its own realm; copy its values into this one so deepEqual can compare them
const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);
const occurrences = (parsed, code) => (finding(parsed, code) || { occurrences: [] }).occurrences;
const examples = (parsed, code) => occurrences(parsed, code).map(o => o.example);
const count = (parsed, code) => (finding(parsed, code) || { count: 0 }).count;

test('the issue\'s reproduction gives one note at the table\'s first cell, and the UDF is unchanged', async () => {
    const { xml, parsed } = await convertBody(reproduction(style('GridTable4-Accent1') + WORD_LOOK), { styles: STYLES });
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'tableStyleConditional', count: 1, examples: ['Alacakli'] }]);
    assert.deepEqual(occurrences(parsed, 'tableStyleConditional'),
        [{ example: 'Alacakli', location: { kind: 'cell', table: 1, row: 1, cell: 1 } }]);

    // The same style without its w:tblStylePr writes the same UDF, and gives no note
    const without = await convertBody(reproduction(style('GridTable4-Accent1') + WORD_LOOK),
        { styles: NORMAL_TABLE + tableStyle('GridTable4-Accent1', { basedOn: 'TableNormal' }) });
    assert.deepEqual(findingSummaries(without.parsed.findings), []);
    assert.equal(xml, without.xml);
    assert.doesNotMatch(xml.match(/<table[^]*<\/table>/)[0], /fillColor|bold="true"|foreground/);
});

test('a firstRow format inherited through w:basedOn is reported the same way', async () => {
    const styles = STYLES + tableStyle('Kurum', { basedOn: 'GridTable4-Accent1' }) +
        tableStyle('KurumAlt', { basedOn: 'Kurum' });
    const { parsed } = await convertBody(reproduction(style('KurumAlt') + WORD_LOOK), { styles });
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'tableStyleConditional', count: 1, examples: ['Alacakli'] }]);

    // The default table style's conditional formatting applies to a table with no style
    const fromDefault = await convertBody(reproduction(''),
        { styles: tableStyle('Varsayilan', { isDefault: true, conditional: FIRST_ROW }) });
    assert.equal(count(fromDefault.parsed, 'tableStyleConditional'), 1);
});

test('a w:tblLook that turns the condition off gives no note', async () => {
    const styles = NORMAL_TABLE +
        tableStyle('Baslik', { basedOn: 'TableNormal', conditional: FIRST_ROW }) +
        tableStyle('Bantli', { basedOn: 'TableNormal', conditional: BAND1 });
    const cases = [
        ['Başlık kapalı', style('Baslik') + look('w:firstRow="0" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="0"'), false],
        // The attribute wins over the hex value
        ['Öznitelik önce', style('Baslik') + look('w:val="0020" w:firstRow="false"'), false],
        ['Bant kapalı', style('Bantli') + look('w:firstRow="1" w:noHBand="1"'), false],
        ['Hex sıfır', style('Baslik') + look('w:val="0000"'), false],
        ['Hex sıfır bant', style('Bantli') + look('w:val="0000"'), true],
        ['Hex bant kapalı', style('Bantli') + look('w:val="0200"'), false],
        // The hex form alone turns firstRow on
        ['Hex başlık', style('Baslik') + look('w:val="0020"'), true],
        ['Hex 04A0', style('Baslik') + look('w:val="04A0"'), true],
        // No w:tblLook, or one that gives nothing: every condition is on, the last row included,
        // so the table's middle row is its one body row
        ['Bakışsız', style('Baslik'), true],
        ['Bakışsız bant', style('Bantli'), true],
        ['Boş bakış', style('Baslik') + '<w:tblLook/>', true],
        ['Bozuk hex', style('Bantli') + look('w:val="xyz"'), true]
    ];
    for (const [name, tblPr, reported] of cases) {
        const { parsed } = await convertBody(table({ tblPr, rows: textRows([[name, 'b'], ['c', 'd'], ['e', 'f']]) }), { styles });
        assert.deepEqual(examples(parsed, 'tableStyleConditional'), reported ? [name] : [], name);
    }
});

test('banding needs rows or columns outside the enabled first and last ones', async () => {
    const styles = NORMAL_TABLE +
        tableStyle('Bant2', { basedOn: 'TableNormal', conditional: tblStylePr('band2Horz', shading('EEEEEE')) }) +
        tableStyle('Bant1', { basedOn: 'TableNormal', conditional: BAND1 }) +
        tableStyle('Sutun2', { basedOn: 'TableNormal', conditional: tblStylePr('band2Vert', shading('EEEEEE')) });
    const headerLook = look('w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="0"');
    const bothRowsLook = look('w:firstRow="1" w:lastRow="1" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="0"');
    const { parsed } = await convertBody([
        // A header row plus one body row: no second band
        table({ tblPr: style('Bant2') + headerLook, rows: textRows([['Tek gövde', 'x'], ['a', 'b']]) }),
        // Two body rows: the second band applies
        table({ tblPr: style('Bant2') + headerLook, rows: textRows([['İki gövde', 'x'], ['a', 'b'], ['c', 'd']]) }),
        // A header and a total row around nothing: no band at all
        table({ tblPr: style('Bant1') + bothRowsLook, rows: textRows([['Gövdesiz', 'x'], ['Toplam', 'y']]) }),
        // Two columns, the first a header column: one body column, no second vertical band
        table({ tblPr: style('Sutun2') + bothRowsLook, rows: textRows([['Tek sütun', 'x']]) }),
        table({ tblPr: style('Sutun2') + bothRowsLook, rows: textRows([['İki sütun', 'x', 'y']]) })
    ].join(p(r('-'))), { styles });
    assert.deepEqual(examples(parsed, 'tableStyleConditional'), ['İki gövde', 'İki sütun']);
});

test('corner cells need both their row and column; wholeTable always applies', async () => {
    const styles = NORMAL_TABLE +
        tableStyle('Kose', { basedOn: 'TableNormal', conditional: tblStylePr('seCell', '<w:rPr><w:b/></w:rPr>') }) +
        tableStyle('Tum', { basedOn: 'TableNormal', conditional: tblStylePr('wholeTable', '<w:rPr><w:sz w:val="20"/></w:rPr>') }) +
        tableStyle('Son', { basedOn: 'TableNormal', conditional: tblStylePr('lastCol', '<w:rPr><w:b/></w:rPr>') });
    const flags = (lastRow, lastColumn) =>
        look(`w:firstRow="0" w:lastRow="${lastRow}" w:firstColumn="0" w:lastColumn="${lastColumn}" w:noHBand="1" w:noVBand="1"`);
    const { parsed } = await convertBody([
        table({ tblPr: style('Kose') + flags(1, 0), rows: textRows([['Yalnız satır', 'x']]) }),
        table({ tblPr: style('Kose') + flags(1, 1), rows: textRows([['İkisi', 'x']]) }),
        table({ tblPr: style('Tum') + look('w:val="0000"'), rows: textRows([['Tüm tablo', 'x']]) }),
        table({ tblPr: style('Son') + flags(0, 0), rows: textRows([['Son kapalı', 'x']]) }),
        table({ tblPr: style('Son') + flags(0, 1), rows: textRows([['Son açık', 'x']]) })
    ].join(p(r('-'))), { styles });
    assert.deepEqual(examples(parsed, 'tableStyleConditional'), ['İkisi', 'Tüm tablo', 'Son açık']);
});

test('a w:tblStylePr with no formatting, and a style with none, give no note', async () => {
    const styles = NORMAL_TABLE +
        tableStyle('Bos', { basedOn: 'TableNormal', conditional: tblStylePr('firstRow', '<w:rPr/><w:pPr></w:pPr><w:tcPr/><w:tblPr/>') + tblStylePr('band1Horz', '') }) +
        tableStyle('TableGrid', { basedOn: 'TableNormal' }) +
        tableStyle('Satir', { basedOn: 'TableNormal', conditional: tblStylePr('firstRow', '<w:trPr><w:tblHeader/></w:trPr>') });
    const { parsed } = await convertBody([
        table({ tblPr: style('Bos'), rows: textRows([['Boş', 'x'], ['a', 'b']]) }),
        table({ tblPr: style('TableGrid'), rows: textRows([['Izgara', 'x'], ['a', 'b']]) }),
        table({ tblPr: style('TableNormal'), rows: textRows([['Normal', 'x'], ['a', 'b']]) }),
        // Only a row property: no rPr, pPr, tcPr or tblPr
        table({ tblPr: style('Satir'), rows: textRows([['Satır', 'x'], ['a', 'b']]) })
    ].join(p(r('-'))), { styles });
    assert.equal(finding(parsed, 'tableStyleConditional'), undefined);

    // Without a styles part there is no style to read
    const noStyles = await convertBody(reproduction(style('GridTable4-Accent1') + WORD_LOOK));
    assert.equal(finding(noStyles.parsed, 'tableStyleConditional'), undefined);
});

test('a nested table with such a style is reported once, at its own first cell', async () => {
    const nested = table({ tblPr: style('GridTable4-Accent1') + WORD_LOOK, rows: textRows([['İç başlık'], ['İç satır']]) });
    const { parsed } = await convertBody(
        p(r('DAVALILAR')) +
        table({ tblPr: style('TableNormal'), rows: [[p(r('Dış')), p('') + nested]] }), { styles: STYLES });
    assert.deepEqual(occurrences(parsed, 'tableStyleConditional'), [
        { example: 'İç başlık', location: { kind: 'cell', table: 1, row: 1, cell: 2, heading: 'DAVALILAR' } }
    ]);

    // An outer table and the table nested in it, both styled, count once each
    const both = await convertBody(
        table({ tblPr: style('GridTable4-Accent1') + WORD_LOOK, rows: [[p(r('Dış')) + nested]] }), { styles: STYLES });
    assert.equal(count(both.parsed, 'tableStyleConditional'), 2);
    assert.deepEqual(examples(both.parsed, 'tableStyleConditional').sort(), ['Dış', 'İç başlık'].sort());
});

test('a table flattened past the nesting limit gives no note', async () => {
    const styled = text => table({ tblPr: style('GridTable4-Accent1') + WORD_LOOK, rows: textRows([[text]]) });
    const deep = table({ rows: [[table({ rows: [[table({ rows: [[styled('Düzleşen')]] })]] })]] });
    const { parsed } = await convertBody(deep, { styles: STYLES });
    assert.equal(finding(parsed, 'tableStyleConditional'), undefined);
    assert.deepEqual(examples(parsed, 'nestedTables'), ['Düzleşen']);
});

test('a centred table with such a style gives both table notes, placement first', async () => {
    const { parsed } = await convertBody(reproduction(style('GridTable4-Accent1') + WORD_LOOK + '<w:jc w:val="center"/>'),
        { styles: STYLES });
    assert.deepEqual(findingSummaries(parsed.findings), [
        { code: 'tablePlacement', count: 1, examples: ['Alacakli'] },
        { code: 'tableStyleConditional', count: 1, examples: ['Alacakli'] }
    ]);
});

test('the petition fixtures give no tableStyleConditional note', async () => {
    for (const petition of petitions) {
        const { DocxParser } = loadConverter();
        const parsed = await new DocxParser().parse(await petition.build());
        assert.ok(!plain(parsed.findings).some(f => f.code === 'tableStyleConditional'), petition.name);
    }
});
