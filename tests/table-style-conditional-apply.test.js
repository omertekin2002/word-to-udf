const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

// A table style's conditional formats (w:tblStylePr) apply their text formatting (w:rPr) and cell
// shading (w:tcPr/w:shd) to the cells the table's w:tblLook gives them: the header row, first and
// last column, banded rows and columns and the corner cells. They layer over the style's
// whole-table formatting in the order Word applies them (MS-OI29500 2.1.252): row banding, column
// banding, first and last column, first and last row, then the corner cells, each later one winning.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
// A table: tblPr and rows of cells, each cell's content (a string is one paragraph of that text,
// an array [content, tcPr] adds cell properties); one grid column per cell of the first row
const table = ({ tblPr = '', rows }) => '<w:tbl>' +
    (tblPr ? `<w:tblPr>${tblPr}</w:tblPr>` : '') +
    `<w:tblGrid>${rows[0].map(() => '<w:gridCol w:w="1500"/>').join('')}</w:tblGrid>` +
    rows.map(cells => `<w:tr>${cells.map(cell => {
        const [content, tcPr] = Array.isArray(cell) ? cell : [cell, ''];
        return `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ''}${content.startsWith('<') ? content : p(r(content))}</w:tc>`;
    }).join('')}</w:tr>`).join('') +
    '</w:tbl>';
// Word writes both band sizes in a style with banded formats: without them it draws no bands
const BANDS = '<w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/>';
const tableStyle = (id, { basedOn = 'TableNormal', tblPr = BANDS, rPr = '', conditional = '' } = {}) =>
    `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/>` +
    `${basedOn ? `<w:basedOn w:val="${basedOn}"/>` : ''}${tblPr ? `<w:tblPr>${tblPr}</w:tblPr>` : ''}` +
    `${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}${conditional}</w:style>`;
const tblStylePr = (type, inner) => `<w:tblStylePr w:type="${type}">${inner}</w:tblStylePr>`;
const shd = fill => `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
const shading = fill => `<w:tcPr>${shd(fill)}</w:tcPr>`;
const style = id => `<w:tblStyle w:val="${id}"/>`;
const look = attributes => `<w:tblLook ${attributes}/>`;
// Word's look for a new table (04A0): header row and first column on, horizontal banding on
const WORD_LOOK = look('w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"');

const NORMAL = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
const NORMAL_TABLE = tableStyle('TableNormal', { basedOn: '' }).replace('w:type="table"', 'w:type="table" w:default="1"');
const FIRST_ROW = tblStylePr('firstRow', `<w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr>${shading('4472C4')}`);
const BAND1 = tblStylePr('band1Horz', shading('D9E2F3'));
// The issue's reproduction
const GRID_TABLE_4 = tableStyle('GridTable4-Accent1', { conditional: FIRST_ROW + BAND1 });
const STYLES = NORMAL + NORMAL_TABLE + GRID_TABLE_4;

// Java-style signed ARGB integer of a hex color, as the generator writes it
const argb = hex => String((0xFF000000 | parseInt(hex, 16)) | 0);

/** The one <content> holding this text */
function contentOf({ doc, content }, text) {
    const found = [...doc.querySelectorAll('content[startOffset]')].filter(el => textOf(el, content) === text);
    assert.equal(found.length, 1, `${JSON.stringify(text)} is held by ${found.length} content elements`);
    return found[0];
}

/** The listed attributes of each text's <content> (null when absent) */
const runs = (result, texts, names = ['bold', 'foreground']) =>
    texts.map(text => names.map(name => contentOf(result, text).getAttribute(name)));

/** The fillColor of each text's <cell> (null when absent) */
const fills = (result, texts) => texts.map(text => contentOf(result, text).closest('cell').getAttribute('fillColor'));

const HEADER = ['true', argb('FFFFFF')];
const BODY = [null, null];

test('the issue\'s reproduction: a bold, white, shaded header row and shaded first band, with no note', async () => {
    const result = await convertBody(
        table({ tblPr: style('GridTable4-Accent1') + WORD_LOOK, rows: [['Alacaklı', 'Tutar'], ['Ali', '1.000 TL'], ['Veli', '2.000 TL']] }),
        { styles: STYLES });

    assert.deepEqual(runs(result, ['Alacaklı', 'Tutar', 'Ali', '1.000 TL', 'Veli']), [HEADER, HEADER, BODY, BODY, BODY]);
    assert.deepEqual(fills(result, ['Alacaklı', 'Tutar', 'Ali', '1.000 TL', 'Veli', '2.000 TL']),
        [argb('4472C4'), argb('4472C4'), argb('D9E2F3'), argb('D9E2F3'), null, null]);
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('w:tblLook decides what applies, from its attributes or its hex w:val alone', async () => {
    const rows = n => [[`Başlık ${n}`, 'x'], [`Bir ${n}`, 'x'], [`İki ${n}`, 'x']];
    const cases = [
        // No header row: the first row is a body row, and banding starts there
        ['a', look('w:firstRow="0" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"'),
            [BODY, BODY, BODY], [argb('D9E2F3'), null, argb('D9E2F3')]],
        ['b', look('w:firstRow="1" w:noHBand="1"'), [HEADER, BODY, BODY], [argb('4472C4'), null, null]],
        ['c', look('w:val="0020"'), [HEADER, BODY, BODY], [argb('4472C4'), argb('D9E2F3'), null]],
        ['d', look('w:val="0220"'), [HEADER, BODY, BODY], [argb('4472C4'), null, null]],
        ['e', look('w:val="0000"'), [BODY, BODY, BODY], [argb('D9E2F3'), null, argb('D9E2F3')]]
    ];
    for (const [n, tblLook, expectedRuns, expectedFills] of cases) {
        const result = await convertBody(table({ tblPr: style('GridTable4-Accent1') + tblLook, rows: rows(n) }), { styles: STYLES });
        const texts = [`Başlık ${n}`, `Bir ${n}`, `İki ${n}`];
        assert.deepEqual(runs(result, texts), expectedRuns, n);
        assert.deepEqual(fills(result, texts), expectedFills, n);
    }
});

test('w:tblStyleRowBandSize="2" shades rows in pairs; 0 turns banding off', async () => {
    const bands = tblStylePr('band1Horz', shading('D9E2F3')) + tblStylePr('band2Horz', shading('EEEEEE'));
    const styles = NORMAL + NORMAL_TABLE +
        tableStyle('Cift', { tblPr: '<w:tblStyleRowBandSize w:val="2"/>', conditional: FIRST_ROW + bands }) +
        tableStyle('Sifir', { tblPr: '<w:tblStyleRowBandSize w:val="0"/>', conditional: bands });
    const texts = ['Başlık', 'r1', 'r2', 'r3', 'r4', 'r5'];
    const result = await convertBody(
        table({ tblPr: style('Cift') + WORD_LOOK, rows: texts.map(text => [text]) }) + p(r('-')) +
        table({ tblPr: style('Sifir') + WORD_LOOK, rows: [['s0'], ['s1'], ['s2']] }), { styles });

    const [band1, band2] = [argb('D9E2F3'), argb('EEEEEE')];
    assert.deepEqual(fills(result, texts), [argb('4472C4'), band1, band1, band2, band2, band1]);
    assert.deepEqual(fills(result, ['s0', 's1', 's2']), [null, null, null]);
});

test('first and last column and last row apply to their cells, a later layer winning in Word\'s order', async () => {
    const styles = NORMAL + NORMAL_TABLE + tableStyle('Hepsi', {
        conditional:
            tblStylePr('firstRow', `<w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr>${shading('4472C4')}`) +
            tblStylePr('firstCol', '<w:rPr><w:i/><w:color w:val="00B050"/></w:rPr>') +
            tblStylePr('lastRow', `<w:rPr><w:color w:val="C00000"/></w:rPr>${shading('FFF2CC')}`) +
            tblStylePr('lastCol', '<w:rPr><w:sz w:val="28"/></w:rPr>') +
            tblStylePr('nwCell', `<w:rPr><w:color w:val="7030A0"/></w:rPr>${shading('000000')}`) +
            tblStylePr('band1Vert', `<w:rPr><w:color w:val="0070C0"/></w:rPr>${shading('DDDDDD')}`)
    });
    const all = look('w:firstRow="1" w:lastRow="1" w:firstColumn="1" w:lastColumn="1" w:noHBand="1" w:noVBand="0"');
    const texts = [['A1', 'B1', 'C1'], ['A2', 'B2', 'C2'], ['A3', 'B3', 'C3']];
    const result = await convertBody(table({ tblPr: style('Hepsi') + all, rows: texts }), { styles });

    const names = ['bold', 'italic', 'size', 'foreground'];
    assert.deepEqual(runs(result, texts.flat(), names), [
        // The corner cell wins over firstRow, which wins over firstCol
        ['true', 'true', '10', argb('7030A0')], ['true', null, '10', argb('FFFFFF')], ['true', null, '14', argb('FFFFFF')],
        // A body cell between the first and last column: the vertical band
        [null, 'true', '10', argb('00B050')], [null, null, '10', argb('0070C0')], [null, null, '14', null],
        // lastRow wins over firstCol and over the band
        [null, 'true', '10', argb('C00000')], [null, null, '10', argb('C00000')], [null, null, '14', argb('C00000')]
    ]);
    assert.deepEqual(fills(result, texts.flat()), [
        argb('000000'), argb('4472C4'), argb('4472C4'),
        null, argb('DDDDDD'), null,
        argb('FFF2CC'), argb('FFF2CC'), argb('FFF2CC')
    ]);
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('column banding wins over row banding, as in Word', async () => {
    const styles = NORMAL + NORMAL_TABLE + tableStyle('Bantlar', {
        conditional: tblStylePr('band1Horz', `<w:rPr><w:b/></w:rPr>${shading('D9E2F3')}`) +
            tblStylePr('band1Vert', shading('EEEEEE'))
    });
    const result = await convertBody(table({ tblPr: style('Bantlar') + look('w:val="0000"'), rows: [['a1', 'b1'], ['a2', 'b2']] }),
        { styles });
    assert.deepEqual(fills(result, ['a1', 'b1', 'a2', 'b2']), [argb('EEEEEE'), argb('D9E2F3'), argb('EEEEEE'), null]);
    assert.deepEqual(runs(result, ['a1', 'b1', 'a2'], ['bold']), [['true'], ['true'], [null]]);
});

test('a conditional format inherited through w:basedOn applies; a child\'s own property wins', async () => {
    const styles = STYLES +
        tableStyle('Kurum', { basedOn: 'GridTable4-Accent1', conditional: tblStylePr('firstRow', '<w:rPr><w:color w:val="FF0000"/></w:rPr>') }) +
        tableStyle('KurumAlt', { basedOn: 'Kurum' });
    const result = await convertBody(table({ tblPr: style('KurumAlt') + WORD_LOOK, rows: [['Başlık'], ['Satır']] }), { styles });

    assert.deepEqual(runs(result, ['Başlık', 'Satır']), [['true', argb('FF0000')], BODY]);
    assert.deepEqual(fills(result, ['Başlık', 'Satır']), [argb('4472C4'), argb('D9E2F3')]);
});

test('a cell\'s own shading, a paragraph style\'s color and a run\'s own formatting win; bold in both styles is bold', async () => {
    const paragraphStyle = (id, rPr) =>
        `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/><w:basedOn w:val="Normal"/><w:rPr>${rPr}</w:rPr></w:style>`;
    const styles = STYLES + paragraphStyle('Renkli', '<w:color w:val="00B050"/>') + paragraphStyle('Kalin', '<w:b/>') +
        tableStyle('Kalin', { rPr: '<w:b/>', conditional: FIRST_ROW });
    const result = await convertBody(
        table({ tblPr: style('GridTable4-Accent1') + WORD_LOOK, rows: [[
            ['Kendi', shd('FFFF00')],
            p(r('Paragraf'), '<w:pStyle w:val="Renkli"/>'),
            p(r('Doğrudan', '<w:b w:val="0"/><w:color w:val="000000"/>')),
            p(r('Toggle'), '<w:pStyle w:val="Kalin"/>')
        ], ['a', 'b', 'c', 'd']] }) +
        // Bold in the whole-table and firstRow layers is one table style level: still bold
        table({ tblPr: style('Kalin') + WORD_LOOK, rows: [['İkisi de']] }),
        { styles });

    assert.deepEqual(fills(result, ['Kendi', 'Paragraf']), [argb('FFFF00'), argb('4472C4')]);
    assert.deepEqual(runs(result, ['Kendi', 'Paragraf', 'Doğrudan', 'Toggle', 'İkisi de']), [
        HEADER, ['true', argb('00B050')], [null, argb('000000')], ['true', argb('FFFFFF')], HEADER
    ]);
});

test('a merged cell stays empty, and a nested table takes only its own table\'s conditional formatting', async () => {
    const nested = table({ tblPr: style('TableNormal'), rows: [['İç 1'], ['İç 2']] });
    const result = await convertBody(
        table({ tblPr: style('GridTable4-Accent1') + WORD_LOOK, rows: [
            [p(r('Dış önce')) + nested + p(r('Dış sonra')), 'Yan'],
            [['Birleşik', '<w:vMerge w:val="restart"/>'], 'Bir'],
            [['Gizli', '<w:vMerge/>'], 'İki']
        ] }), { styles: STYLES });

    // The nested cells take none of the outer header's bold or white color, but have no fill of
    // their own, so their automatic-color text sits on the header's dark blue and is drawn white
    const onHeaderFill = [null, argb('FFFFFF')];
    assert.deepEqual(runs(result, ['Dış önce', 'İç 1', 'İç 2', 'Dış sonra']), [HEADER, onHeaderFill, onHeaderFill, HEADER]);
    assert.deepEqual(fills(result, ['İç 1', 'İç 2', 'Bir', 'İki']), [null, null, argb('D9E2F3'), null]);
    assert.ok(!result.content.includes('Gizli'));
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('vertical bands follow the grid column a cell starts at, after spans and w:gridBefore', async () => {
    const styles = NORMAL + NORMAL_TABLE + tableStyle('Sutunlar', {
        conditional: tblStylePr('band1Vert', shading('D9E2F3')) + tblStylePr('band2Vert', shading('EEEEEE'))
    });
    const tc = (text, tcPr = '') => `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ''}${p(r(text))}</w:tc>`;
    const result = await convertBody('<w:tbl><w:tblPr>' + style('Sutunlar') + look('w:val="0200"') + '</w:tblPr>' +
        `<w:tblGrid>${'<w:gridCol w:w="1500"/>'.repeat(4)}</w:tblGrid>` +
        `<w:tr>${tc('c0')}${tc('c1')}${tc('c2')}${tc('c3')}</w:tr>` +
        // Columns 0-1, 2 and 3
        `<w:tr>${tc('Geniş', '<w:gridSpan w:val="2"/>')}${tc('s2')}${tc('s3')}</w:tr>` +
        // Columns 1, 2 and 3
        `<w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr>${tc('g1')}${tc('g2')}${tc('g3')}</w:tr>` +
        '</w:tbl>', { styles });

    const [band1, band2] = [argb('D9E2F3'), argb('EEEEEE')];
    assert.deepEqual(fills(result, ['c0', 'c1', 'c2', 'c3']), [band1, band2, band1, band2]);
    assert.deepEqual(fills(result, ['Geniş', 's2', 's3']), [band1, band1, band2]);
    assert.deepEqual(fills(result, ['g1', 'g2', 'g3']), [band2, band1, band2]);
});

test('a table flattened past the nesting limit keeps only its style\'s whole-table run properties', async () => {
    const styles = STYLES + tableStyle('Kalin', { rPr: '<w:i/>', conditional: FIRST_ROW });
    const styled = table({ tblPr: style('Kalin') + WORD_LOOK, rows: [['Düzleşen başlık'], ['Düzleşen satır']] });
    const deep = table({ rows: [[table({ rows: [[table({ rows: [[styled]] })]] })]] });
    const result = await convertBody(deep, { styles });

    assert.deepEqual(runs(result, ['Düzleşen başlık', 'Düzleşen satır'], ['bold', 'italic', 'foreground']),
        [[null, 'true', null], [null, 'true', null]]);
});

test('a table with no w:tblLook takes Word\'s default look 04A0: no last row or last column format', async () => {
    const styles = STYLES + tableStyle('Toplam', {
        conditional: FIRST_ROW + BAND1 + tblStylePr('lastRow', `<w:rPr><w:vanish/></w:rPr>${shading('FFF2CC')}`) +
            tblStylePr('lastCol', '<w:rPr><w:i/></w:rPr>')
    });
    const result = await convertBody(table({ tblPr: style('Toplam'), rows: [['Başlık', 'x'], ['Bir', 'y'], ['Son', 'z']] }), { styles });

    assert.deepEqual(runs(result, ['Başlık', 'Bir', 'Son', 'z'], ['bold', 'italic']), [['true', null], [null, null], [null, null], [null, null]]);
    assert.deepEqual(fills(result, ['Başlık', 'Bir', 'Son']), [argb('4472C4'), argb('D9E2F3'), null]);
});

test('the header rows (w:tblHeader) right after the first row take the firstRow format; banding starts after them', async () => {
    const tc = text => `<w:tc>${p(r(text))}</w:tc>`;
    const header = '<w:trPr><w:tblHeader/></w:trPr>';
    const tableOf = rows => '<w:tbl><w:tblPr>' + style('GridTable4-Accent1') + WORD_LOOK + '</w:tblPr>' +
        '<w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' +
        rows.map(([trPr, text]) => `<w:tr>${trPr}${tc(text)}</w:tr>`).join('') + '</w:tbl>';
    const result = await convertBody(
        tableOf([[header, 'H1'], [header, 'H2'], ['', 'B1'], ['', 'B2'], [header, 'B3']]) + p(r('-')) +
        // A w:tblHeader row after a row that isn't one is a body row
        tableOf([['', 'X1'], [header, 'X2'], ['', 'X3']]) + p(r('-')) +
        tableOf([[header, 'Y1'], ['<w:trPr><w:tblHeader w:val="0"/></w:trPr>', 'Y2']]),
        { styles: STYLES });

    assert.deepEqual(runs(result, ['H1', 'H2', 'B1', 'B2', 'B3']), [HEADER, HEADER, BODY, BODY, BODY]);
    assert.deepEqual(fills(result, ['H1', 'H2', 'B1', 'B2', 'B3']),
        [argb('4472C4'), argb('4472C4'), argb('D9E2F3'), null, argb('D9E2F3')]);
    assert.deepEqual(runs(result, ['X1', 'X2', 'X3', 'Y1', 'Y2']), [HEADER, BODY, BODY, HEADER, BODY]);
});

test('a wholeTable conditional format is ignored, as in Word; a solid shading fills with its pattern color', async () => {
    const styles = STYLES + tableStyle('Tum', {
        rPr: '<w:i/>',
        conditional: tblStylePr('wholeTable', `<w:rPr><w:vanish/><w:color w:val="FF0000"/></w:rPr>${shading('EEEEEE')}`) +
            tblStylePr('firstRow', '<w:rPr><w:color w:val="FFFFFF"/></w:rPr><w:tcPr><w:shd w:val="solid" w:color="1F3864" w:fill="FFFFFF"/></w:tcPr>')
    });
    const result = await convertBody(
        table({ tblPr: style('Tum') + WORD_LOOK, rows: [['Başlık'], ['Satır'], [['Kendi', '<w:shd w:val="solid" w:color="auto" w:fill="FFFF00"/>']]] }),
        { styles });

    assert.deepEqual(runs(result, ['Başlık', 'Satır'], ['italic', 'foreground']), [['true', argb('FFFFFF')], ['true', null]]);
    assert.deepEqual(fills(result, ['Başlık', 'Satır', 'Kendi']), [argb('1F3864'), null, argb('000000')]);
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});
