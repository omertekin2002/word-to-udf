const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

// A table style's conditional formats (w:tblStylePr) apply their borders (w:tcPr/w:tcBorders) and
// paragraph properties (w:pPr) to the cells the table's w:tblLook gives them. A format's top, left,
// bottom and right are the outer edges of the region it covers (the header row, a row band, the
// first column...), and its insideH and insideV the edges between the cells inside that region.
// They layer over the table's and the style's cell borders, and under a cell's own w:tcBorders, in
// the order Word applies the formats (MS-OI29500 2.1.252): row banding, column banding, first and
// last column, first and last row, then the corner cells, each later one winning edge by edge.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
// A table: tblPr and rows of cells, each cell's text (an array [text, tcPr, pPr] adds cell and
// paragraph properties); one grid column per cell of the first row
const table = ({ tblPr = '', rows }) => '<w:tbl>' +
    (tblPr ? `<w:tblPr>${tblPr}</w:tblPr>` : '') +
    `<w:tblGrid>${rows[0].map(() => '<w:gridCol w:w="1500"/>').join('')}</w:tblGrid>` +
    rows.map(cells => `<w:tr>${cells.map(cell => {
        const [text, tcPr, pPr] = Array.isArray(cell) ? cell : [cell, '', ''];
        return `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ''}${p(r(text), pPr)}</w:tc>`;
    }).join('')}</w:tr>`).join('') +
    '</w:tbl>';
// Word writes both band sizes in a style with banded formats: without them it draws no bands
const BANDS = '<w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/>';
const tableStyle = (id, { tblPr = BANDS, conditional = '' } = {}) =>
    `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/><w:basedOn w:val="TableNormal"/>` +
    `${tblPr ? `<w:tblPr>${tblPr}</w:tblPr>` : ''}${conditional}</w:style>`;
const tblStylePr = (type, inner) => `<w:tblStylePr w:type="${type}">${inner}</w:tblStylePr>`;
// A border element: w:val, w:sz and w:color
const line = (edge, val, sz = 4, color = 'auto') => val === 'nil'
    ? `<w:${edge} w:val="nil"/>`
    : `<w:${edge} w:val="${val}" w:sz="${sz}" w:space="0" w:color="${color}"/>`;
const tcBorders = lines => `<w:tcPr><w:tcBorders>${lines.join('')}</w:tcBorders></w:tcPr>`;
const style = id => `<w:tblStyle w:val="${id}"/>`;
const look = attributes => `<w:tblLook ${attributes}/>`;
// Word's look for a new table (04A0): header row and first column on, horizontal banding on
const WORD_LOOK = look('w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"');
const lookOf = ({ firstRow = 0, lastRow = 0, firstColumn = 0, lastColumn = 0, noHBand = 1, noVBand = 1 }) =>
    look(`w:firstRow="${firstRow}" w:lastRow="${lastRow}" w:firstColumn="${firstColumn}" w:lastColumn="${lastColumn}" ` +
        `w:noHBand="${noHBand}" w:noVBand="${noVBand}"`);

const NORMAL = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
const NORMAL_TABLE = '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style>';

// The issue's reproduction: Grid Table 4's light 8EAADB grid, and a header row centred with 6 pt
// above and below, drawn in 4472C4 with a double line under it and no line between its cells
const GT4 = tableStyle('GT4', {
    tblPr: `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
        .map(edge => line(edge, 'single', 4, '8EAADB')).join('')}</w:tblBorders>`,
    conditional: tblStylePr('firstRow',
        '<w:pPr><w:spacing w:before="120" w:after="120"/><w:jc w:val="center"/></w:pPr>' +
        '<w:rPr><w:b/></w:rPr>' +
        tcBorders([line('top', 'single', 4, '4472C4'), line('left', 'single', 4, '4472C4'),
            line('bottom', 'double', 12, '4472C4'), line('right', 'single', 4, '4472C4'), line('insideV', 'nil')]))
});
const STYLES = NORMAL + NORMAL_TABLE + GT4;
const ROWS = [['Alacaklı', 'Tutar'], ['Ali', '1.000 TL'], ['Veli', '2.000 TL']];

// Java-style signed ARGB integer of a hex color, as the generator writes it
const argb = hex => String((0xFF000000 | parseInt(hex, 16)) | 0);
// A parsed border line
const L = (val, size, color) => ({ val, size, color });
const LIGHT = L('single', 4, '8EAADB');
const BLUE = L('single', 4, '4472C4');
const DOUBLE = L('double', 12, '4472C4');

/** The one <content> holding this text */
function contentOf({ doc, content }, text) {
    const found = [...doc.querySelectorAll('content[startOffset]')].filter(el => textOf(el, content) === text);
    assert.equal(found.length, 1, `${JSON.stringify(text)} is held by ${found.length} content elements`);
    return found[0];
}

/** The listed attributes of the element (<cell> or <paragraph>) around each text's <content> */
const attributes = (result, texts, element, names) =>
    texts.map(text => names.map(name => contentOf(result, text).closest(element).getAttribute(name)));
const CELL = ['borderSpec', 'borderStyle', 'borderWidth', 'borderColor'];
const PARAGRAPH = ['Alignment', 'SpaceAbove', 'SpaceBelow'];

/** Each parsed cell's resolved edges, as plain data, row by row, of the result's nth table */
const edges = (result, n = 0) => JSON.parse(JSON.stringify(
    result.parsed.elements.filter(element => element.type === 'table')[n].rows.map(row => row.cells.map(cell => cell.borders))));
const codes = result => findingSummaries(result.parsed.findings).map(finding => finding.code);

test('the issue\'s reproduction: a centred header row with blue outer lines, a double bottom line and no inside line', async () => {
    const result = await convertBody(table({ tblPr: style('GT4') + WORD_LOOK, rows: ROWS }), { styles: STYLES });
    const [header, first, last] = edges(result);

    assert.deepEqual(header, [
        { top: BLUE, right: null, bottom: DOUBLE, left: BLUE },
        { top: BLUE, right: BLUE, bottom: DOUBLE, left: null }
    ]);
    // The first body row shares the double line under the header (the heavier line of a shared
    // edge); its other edges, and the last row, keep the table's light grid
    assert.deepEqual(first, [
        { top: DOUBLE, right: LIGHT, bottom: LIGHT, left: LIGHT },
        { top: DOUBLE, right: LIGHT, bottom: LIGHT, left: LIGHT }
    ]);
    assert.deepEqual(last, [
        { top: LIGHT, right: LIGHT, bottom: LIGHT, left: LIGHT },
        { top: LIGHT, right: LIGHT, bottom: LIGHT, left: LIGHT }
    ]);

    // The header cells draw no edge between them (borderSpec: 13 top, bottom, left; 7 top, right,
    // bottom), with the heaviest of their lines; the last row keeps the 8EAADB grid
    assert.deepEqual(attributes(result, ['Alacaklı', 'Tutar', 'Veli', '2.000 TL'], 'cell', CELL), [
        ['13', 'borderStyle-double', '1.5', argb('4472C4')],
        ['7', 'borderStyle-double', '1.5', argb('4472C4')],
        [null, 'borderStyle-solid', '0.5', argb('8EAADB')],
        [null, 'borderStyle-solid', '0.5', argb('8EAADB')]
    ]);
    // The header paragraphs are centred with 6 pt above and below; the body keeps the default
    assert.deepEqual(attributes(result, ['Alacaklı', 'Tutar', 'Ali', '1.000 TL'], 'paragraph', PARAGRAPH), [
        ['1', '6.0', '6.0'],
        ['1', '6.0', '6.0'],
        ['0', null, null],
        ['0', null, null]
    ]);
    assert.ok(!codes(result).includes('tableStyleConditional'), codes(result).join());
});

test('w:tblLook turning the header row off leaves its borders and paragraph layout unapplied', async () => {
    const tblLooks = [
        lookOf({ firstRow: 0, firstColumn: 1, noHBand: 0 }),
        look('w:val="0000"')
    ];
    for (const tblLook of tblLooks) {
        const result = await convertBody(table({ tblPr: style('GT4') + tblLook, rows: ROWS }), { styles: STYLES });
        assert.deepEqual(edges(result)[0], [
            { top: LIGHT, right: LIGHT, bottom: LIGHT, left: LIGHT },
            { top: LIGHT, right: LIGHT, bottom: LIGHT, left: LIGHT }
        ], tblLook);
        assert.deepEqual(attributes(result, ['Alacaklı', 'Tutar'], 'paragraph', PARAGRAPH), [['0', null, null], ['0', null, null]], tblLook);
    }
});

test('a cell\'s own w:tcBorders and a paragraph\'s own w:pPr still win over the header row\'s', async () => {
    const own = tcBorders([line('top', 'single', 16, '000000'), line('right', 'dotted', 4, 'FF0000')]).slice('<w:tcPr>'.length, -'</w:tcPr>'.length);
    const result = await convertBody(table({
        tblPr: style('GT4') + WORD_LOOK,
        rows: [[['Alacaklı', own, '<w:jc w:val="left"/><w:spacing w:before="0"/>'], 'Tutar'], ['Ali', '1.000 TL']]
    }), { styles: STYLES });
    const DOTTED = L('dotted', 4, 'FF0000');

    // Its own top wins; its own dotted right is the line of the edge it shares with the next cell
    assert.deepEqual(edges(result)[0], [
        { top: L('single', 16, '000000'), right: DOTTED, bottom: DOUBLE, left: BLUE },
        { top: BLUE, right: BLUE, bottom: DOUBLE, left: DOTTED }
    ]);
    assert.deepEqual(attributes(result, ['Alacaklı', 'Tutar'], 'paragraph', PARAGRAPH), [['0', null, '6.0'], ['1', '6.0', '6.0']]);
});

const RED = L('single', 8, 'FF0000');
const GREEN = L('single', 4, '00B050');
const PURPLE = L('single', 4, '7030A0');

test('a row band spanning two rows (w:tblStyleRowBandSize) has its outer edges around both rows and insideH between them', async () => {
    const styles = NORMAL + NORMAL_TABLE + tableStyle('Bant', {
        tblPr: '<w:tblStyleRowBandSize w:val="2"/>',
        conditional: tblStylePr('band1Horz', tcBorders([
            line('top', 'single', 8, 'FF0000'), line('bottom', 'single', 8, 'FF0000'),
            line('left', 'single', 8, 'FF0000'), line('right', 'single', 8, 'FF0000'),
            line('insideH', 'single', 4, '00B050'), line('insideV', 'single', 4, '7030A0')]))
    });
    const rows = [['a1', 'b1'], ['a2', 'b2'], ['a3', 'b3'], ['a4', 'b4'], ['a5', 'b5']];
    const result = await convertBody(table({ tblPr: style('Bant') + lookOf({ noHBand: 0 }), rows }), { styles });
    const [r1, r2, r3, r4, r5] = edges(result);

    // Rows 1 and 2 are the first band
    assert.deepEqual(r1, [
        { top: RED, right: PURPLE, bottom: GREEN, left: RED },
        { top: RED, right: RED, bottom: GREEN, left: PURPLE }
    ]);
    assert.deepEqual(r2, [
        { top: GREEN, right: PURPLE, bottom: RED, left: RED },
        { top: GREEN, right: RED, bottom: RED, left: PURPLE }
    ]);
    // Rows 3 and 4, the second band, have no format: only the line they share with a band
    assert.deepEqual(r3, [{ top: RED, right: null, bottom: null, left: null }, { top: RED, right: null, bottom: null, left: null }]);
    assert.deepEqual(r4, [{ top: null, right: null, bottom: RED, left: null }, { top: null, right: null, bottom: RED, left: null }]);
    // Row 5 starts the next first band, a region of its own
    assert.deepEqual(r5, [
        { top: RED, right: PURPLE, bottom: RED, left: RED },
        { top: RED, right: RED, bottom: RED, left: PURPLE }
    ]);
});

test('a header of several rows (w:tblHeader) is one region: insideH between its rows, bottom under the last', async () => {
    const styles = NORMAL + NORMAL_TABLE + tableStyle('Baslik', {
        conditional: tblStylePr('firstRow', tcBorders([line('bottom', 'single', 8, 'FF0000'), line('insideH', 'single', 4, '00B050')]))
    });
    // Two rows repeated as header rows, then a body row
    const row = (text, trPr = '') => `<w:tr>${trPr}<w:tc>${p(r(text))}</w:tc></w:tr>`;
    const header = '<w:trPr><w:tblHeader/></w:trPr>';
    const tbl = `<w:tbl><w:tblPr>${style('Baslik') + lookOf({ firstRow: 1 })}</w:tblPr>` +
        '<w:tblGrid><w:gridCol w:w="1500"/></w:tblGrid>' + row('h1', header) + row('h2', header) + row('g') + '</w:tbl>';
    const result = await convertBody(tbl, { styles });
    assert.deepEqual(edges(result), [
        [{ top: null, right: null, bottom: GREEN, left: null }],
        [{ top: GREEN, right: null, bottom: RED, left: null }],
        [{ top: RED, right: null, bottom: null, left: null }]
    ]);
});

test('a first and a last column are regions down the table: insideH between their cells, left and right around them', async () => {
    const BLUE2 = L('single', 8, '0070C0');
    const styles = NORMAL + NORMAL_TABLE + tableStyle('Sutun', {
        conditional:
            tblStylePr('firstCol', tcBorders([
                line('top', 'single', 8, 'FF0000'), line('bottom', 'single', 8, 'FF0000'),
                line('left', 'single', 8, 'FF0000'), line('right', 'single', 8, 'FF0000'),
                line('insideH', 'single', 4, '00B050'), line('insideV', 'single', 4, '7030A0')])) +
            tblStylePr('lastCol', tcBorders([line('right', 'single', 8, '0070C0'), line('insideH', 'nil')]))
    });
    const rows = [['a1', 'b1', 'c1'], ['a2', 'b2', 'c2'], ['a3', 'b3', 'c3']];
    const result = await convertBody(table({ tblPr: style('Sutun') + lookOf({ firstColumn: 1, lastColumn: 1 }), rows }), { styles });
    const cells = edges(result);

    assert.deepEqual(cells.map(row => row[0]), [
        { top: RED, right: RED, bottom: GREEN, left: RED },
        { top: GREEN, right: RED, bottom: GREEN, left: RED },
        { top: GREEN, right: RED, bottom: RED, left: RED }
    ]);
    // The middle column shares only the first column's right line
    assert.deepEqual(cells.map(row => row[1]), [1, 2, 3].map(() => ({ top: null, right: null, bottom: null, left: RED })));
    // The last column: its right line; insideH nil leaves no line between its cells
    assert.deepEqual(cells.map(row => row[2]), [1, 2, 3].map(() => ({ top: null, right: BLUE2, bottom: null, left: null })));
});

test('a column band of two columns (w:tblStyleColBandSize) has insideV between its columns', async () => {
    const styles = NORMAL + NORMAL_TABLE + tableStyle('Dikey', {
        tblPr: '<w:tblStyleColBandSize w:val="2"/>',
        conditional: tblStylePr('band1Vert', tcBorders([
            line('left', 'single', 8, 'FF0000'), line('right', 'single', 8, 'FF0000'), line('insideV', 'single', 4, '00B050')]))
    });
    const result = await convertBody(table({ tblPr: style('Dikey') + lookOf({ noVBand: 0 }), rows: [['a', 'b', 'c', 'd', 'e']] }), { styles });
    assert.deepEqual(edges(result)[0].map(cell => [cell.left, cell.right]), [
        [RED, GREEN], [GREEN, RED],
        [RED, null], [null, RED],
        [RED, RED]
    ]);
});

test('formats layer edge by edge in Word\'s order: banding, then columns, then rows, then the corner cell', async () => {
    const X = L('single', 4, 'AAAAAA');
    const Y = L('single', 4, 'BBBBBB');
    const Z = L('single', 4, 'CCCCCC');
    const W = L('single', 4, 'DDDDDD');
    const styles = NORMAL + NORMAL_TABLE + tableStyle('Kat', {
        conditional:
            // Listed in the reverse order: the order in the style doesn't matter
            tblStylePr('nwCell', tcBorders([line('left', 'single', 4, 'DDDDDD')])) +
            tblStylePr('firstRow', tcBorders([line('top', 'single', 4, 'CCCCCC'), line('left', 'single', 4, 'CCCCCC')])) +
            tblStylePr('firstCol', tcBorders([line('top', 'single', 4, 'BBBBBB'), line('left', 'single', 4, 'BBBBBB')])) +
            tblStylePr('band1Horz', tcBorders([line('left', 'single', 4, 'AAAAAA'), line('bottom', 'single', 4, 'AAAAAA')]))
    });
    const rows = [['a1', 'b1'], ['a2', 'b2'], ['a3', 'b3']];
    const result = await convertBody(table({ tblPr: style('Kat') + lookOf({ firstRow: 1, firstColumn: 1, noHBand: 0 }), rows }), { styles });
    const [r1, r2] = edges(result);

    // The corner cell's left wins over the header row's and the first column's; the header row's
    // top wins over the first column's
    assert.deepEqual([r1[0].top, r1[0].left], [Z, W]);
    assert.deepEqual([r1[1].top, r1[1].left], [Z, null]);
    // Below the header: the first column's left wins over the band's; the band's bottom stays
    assert.deepEqual([r2[0].left, r2[0].bottom], [Y, X]);
    assert.deepEqual([r2[1].left, r2[1].bottom], [null, X]);
});

test('a conditional format\'s paragraph properties apply in the cells it covers, under the paragraph style', async () => {
    const styles = NORMAL + NORMAL_TABLE +
        '<w:style w:type="paragraph" w:styleId="Sag"><w:name w:val="Sag"/><w:pPr><w:jc w:val="right"/></w:pPr></w:style>' +
        tableStyle('Paragraf', {
            conditional: tblStylePr('lastRow', '<w:pPr><w:jc w:val="center"/><w:ind w:left="720"/></w:pPr>')
        });
    const result = await convertBody(table({
        tblPr: style('Paragraf') + lookOf({ lastRow: 1 }),
        rows: [['Kalem', 'x'], ['Toplam', ['Stilli', '', '<w:pStyle w:val="Sag"/>']]]
    }), { styles });
    assert.deepEqual(attributes(result, ['Kalem', 'Toplam', 'Stilli'], 'paragraph', ['Alignment', 'LeftIndent']), [
        ['0', '0.0'],
        ['1', '36.0'],
        ['2', '36.0']
    ]);
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('a spanning cell partly adjacent to a conditional region leaves partial borders on the narrower covered cell', async () => {
    const styles = NORMAL + NORMAL_TABLE + tableStyle('Genis', {
        conditional: tblStylePr('firstCol', tcBorders([
            line('top', 'single', 8, 'FF0000'),
            line('bottom', 'single', 8, 'FF0000'),
            line('insideH', 'single', 4, '00B050')
        ]))
    });
    const wide = text => `<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>${p(r(text))}</w:tc>`;
    const cell = text => `<w:tc>${p(r(text))}</w:tc>`;
    const tbl = rows => `<w:tbl><w:tblPr>${style('Genis') + lookOf({ firstColumn: 1 })}</w:tblPr>` +
        '<w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid>' +
        rows.map(cells => `<w:tr>${cells}</w:tr>`).join('') + '</w:tbl>';

    // Wide cell above two ordinary cells: only the first column below is inside firstCol, so
    // insideH stays on A2's top and neither insideH nor outer bottom spreads across Wide to B2
    const above = await convertBody(tbl([wide('Wide'), cell('A2') + cell('B2')]), { styles });
    assert.deepEqual(edges(above), [
        [{ top: RED, right: null, bottom: null, left: null }],
        [
            { top: GREEN, right: null, bottom: RED, left: null },
            { top: null, right: null, bottom: null, left: null }
        ]
    ]);

    // Symmetric: wide cell below two ordinary cells
    const below = await convertBody(tbl([cell('A1') + cell('B1'), wide('Wide')]), { styles });
    assert.deepEqual(edges(below), [
        [
            { top: RED, right: null, bottom: GREEN, left: null },
            { top: null, right: null, bottom: null, left: null }
        ],
        [{ top: null, right: null, bottom: RED, left: null }]
    ]);
});

test('a conditional nil border clears a shared table grid line, while none lets it show and a cell\'s own border wins', async () => {
    const grid = `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
        .map(edge => line(edge, 'single', 4, '8EAADB')).join('')}</w:tblBorders>`;
    const styles = NORMAL + NORMAL_TABLE +
        tableStyle('NilSutun', {
            tblPr: grid,
            conditional: tblStylePr('firstCol', tcBorders([line('right', 'nil')]))
        }) +
        tableStyle('NoneSutun', {
            tblPr: grid,
            conditional: tblStylePr('firstCol', tcBorders(['<w:right w:val="none"/>']))
        });

    // firstCol right="nil" suppresses the table's insideV divider on both adjacent cells
    const cleared = await convertBody(table({
        tblPr: style('NilSutun') + lookOf({ firstColumn: 1 }),
        rows: [['A1', 'B1'], ['A2', 'B2']]
    }), { styles });
    assert.deepEqual(edges(cleared), [
        [{ top: LIGHT, right: null, bottom: LIGHT, left: LIGHT }, { top: LIGHT, right: LIGHT, bottom: LIGHT, left: null }],
        [{ top: LIGHT, right: null, bottom: LIGHT, left: LIGHT }, { top: LIGHT, right: LIGHT, bottom: LIGHT, left: null }]
    ]);

    // The adjacent cell's own w:tcBorders still wins over firstCol's nil
    const ownLeft = '<w:tcBorders><w:left w:val="single" w:sz="8" w:space="0" w:color="FF0000"/></w:tcBorders>';
    const overridden = await convertBody(table({
        tblPr: style('NilSutun') + lookOf({ firstColumn: 1 }),
        rows: [['A1', ['B1', ownLeft]]]
    }), { styles });
    assert.deepEqual(edges(overridden), [
        [{ top: LIGHT, right: RED, bottom: LIGHT, left: LIGHT }, { top: LIGHT, right: LIGHT, bottom: LIGHT, left: RED }]
    ]);

    // firstCol right="none" lets the opposing cell's table grid line show (MS-OI29500 2.1.169)
    const kept = await convertBody(table({
        tblPr: style('NoneSutun') + lookOf({ firstColumn: 1 }),
        rows: [['A1', 'B1']]
    }), { styles });
    assert.deepEqual(edges(kept), [
        [{ top: LIGHT, right: LIGHT, bottom: LIGHT, left: LIGHT }, { top: LIGHT, right: LIGHT, bottom: LIGHT, left: LIGHT }]
    ]);

    // A conditional insideH="nil" on a narrower cell clears the spanning cell's shared edge too,
    // while the uncovered neighbour keeps its own table grid line
    const spanStyles = NORMAL + NORMAL_TABLE + tableStyle('NilIci', {
        tblPr: grid,
        conditional: tblStylePr('firstCol', tcBorders([line('insideH', 'nil')]))
    });
    const wide = text => `<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>${p(r(text))}</w:tc>`;
    const cell = text => `<w:tc>${p(r(text))}</w:tc>`;
    const spanTbl = `<w:tbl><w:tblPr>${style('NilIci') + lookOf({ firstColumn: 1 })}</w:tblPr>` +
        '<w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid>' +
        `<w:tr>${wide('Wide')}</w:tr><w:tr>${cell('A2')}${cell('B2')}</w:tr></w:tbl>`;
    const spanResult = await convertBody(spanTbl, { styles: spanStyles });
    assert.deepEqual(edges(spanResult), [
        [{ top: LIGHT, right: LIGHT, bottom: null, left: LIGHT }],
        [
            { top: null, right: LIGHT, bottom: LIGHT, left: LIGHT },
            { top: LIGHT, right: LIGHT, bottom: LIGHT, left: LIGHT }
        ]
    ]);
    assert.deepEqual(attributes(spanResult, ['Wide', 'A2', 'B2'], 'cell', ['borderSpec']), [['11'], ['14'], [null]]);
});
