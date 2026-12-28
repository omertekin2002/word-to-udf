const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, findingSummaries } = require('./helpers');

// Table property exceptions (w:tr/w:tblPrEx, ECMA-376 17.4.61): the table properties of a row that
// differ from the rest of its table, as Word writes when two tables with different borders are
// joined, when rows are pasted from another table, and in documents converted from .doc templates.
// A row's w:tblBorders exception is applied to its cells; its alignment, indent, cell spacing, cell
// margins and shading are reported at its first cell. Table-level shading (w:tblPr/w:shd) is
// reported too: the UDF has only each cell's fillColor.

const p = text => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
// A table of 2000-twip columns: rows of { tblPrEx, trPr, cells: [text or [text, tcPr]] }
const table = (rows, tblPr = '') => '<w:tbl>' +
    (tblPr ? `<w:tblPr>${tblPr}</w:tblPr>` : '') +
    `<w:tblGrid>${rows[0].cells.map(() => '<w:gridCol w:w="2000"/>').join('')}</w:tblGrid>` +
    rows.map(({ tblPrEx = '', trPr = '', cells }) => '<w:tr>' +
        (tblPrEx ? `<w:tblPrEx>${tblPrEx}</w:tblPrEx>` : '') +
        (trPr ? `<w:trPr>${trPr}</w:trPr>` : '') +
        cells.map(cell => {
            const [text, tcPr = ''] = Array.isArray(cell) ? cell : [cell];
            return `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ''}${p(text)}</w:tc>`;
        }).join('') + '</w:tr>').join('') +
    '</w:tbl>';

// Border elements: edges('single', 'top', 'insideH') -> <w:top w:val="single" .../><w:insideH .../>
const edges = (val, ...names) => names
    .map(name => `<w:${name} w:val="${val}" w:sz="4" w:space="0" w:color="auto"/>`).join('');
const ALL_EDGES = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'];
const tblBorders = inner => `<w:tblBorders>${inner}</w:tblBorders>`;
const tcBorders = inner => `<w:tcBorders>${inner}</w:tcBorders>`;
const shd = fill => `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
const margins = (tag, sides) => `<w:${tag}>${Object.entries(sides).map(([side, w]) =>
    `<w:${side} w:w="${w}" w:type="dxa"/>`).join('')}</w:${tag}>`;

// Word's default table style ("Normal Table"): default cell margins, no borders
const NORMAL_TABLE = '<w:style w:type="table" w:default="1" w:styleId="NormalTable"><w:name w:val="Normal Table"/>' +
    '<w:tblPr><w:tblInd w:w="0" w:type="dxa"/>' + margins('tblCellMar', { top: 0, left: 108, bottom: 0, right: 108 }) +
    '</w:tblPr></w:style>';
const STYLES = { styles: NORMAL_TABLE };

// The parser runs in its own realm; copy its values into this one so deepEqual can compare them
const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);
const occurrences = (parsed, code) => (finding(parsed, code) || { occurrences: [] }).occurrences;

const tableElement = doc => doc.querySelector('elements table');
const cellRows = doc => [...doc.querySelectorAll('elements table row')].map(row => [...row.querySelectorAll('cell')]);
const attributes = (doc, name) => cellRows(doc).map(cells => cells.map(cell => cell.getAttribute(name)));
const cellAt = (row, cell) => ({ kind: 'cell', table: 1, row, cell });

// The issue's reproduction: a party/amount table whose first two rows have no borders and whose
// last two were joined from a bordered table
const JOINED = table([
    { cells: ['Davacı', 'Ali Veli'] },
    { cells: ['Davalı', 'Ayşe Fatma'] },
    { tblPrEx: tblBorders(edges('single', ...ALL_EDGES)), cells: ['Harç', '500 TL'] },
    { tblPrEx: tblBorders(edges('single', ...ALL_EDGES)), cells: ['Toplam', '750 TL'] }
]);

test('the joined-tables case: the rows with border exceptions are bordered, the others aren\'t, and nothing is reported', async () => {
    const { doc, parsed } = await convertBody(JOINED, STYLES);
    assert.equal(tableElement(doc).getAttribute('border'), 'borderCell');
    // Row 1 draws nothing; row 2 shares only the line along row 3's top (bottom bit, 4); rows 3
    // and 4 draw every edge, so they take the table's border with no borderSpec
    assert.deepEqual(attributes(doc, 'border'), [['borderNone', 'borderNone'], [null, null], [null, null], [null, null]]);
    assert.deepEqual(attributes(doc, 'borderSpec'), [[null, null], ['4', '4'], [null, null], [null, null]]);
    assert.deepEqual(findingSummaries(parsed.findings), []);
});

test('without the exceptions the same table has no borders, as before', async () => {
    const { doc, parsed } = await convertBody(table([
        { cells: ['Davacı', 'Ali Veli'] },
        { cells: ['Harç', '500 TL'] }
    ]), STYLES);
    assert.equal(tableElement(doc).getAttribute('border'), 'borderNone');
    assert.deepEqual(attributes(doc, 'borderSpec'), [[null, null], [null, null]]);
    assert.deepEqual(findingSummaries(parsed.findings), []);
});

test('a bordered table with an all-nil exception row writes that row without borders of its own', async () => {
    const bordered = tblBorders(edges('single', ...ALL_EDGES));
    const { doc, parsed } = await convertBody(table([
        { cells: ['A1', 'B1'] },
        { tblPrEx: tblBorders(edges('nil', ...ALL_EDGES)), cells: ['A2', 'B2'] }
    ], bordered), STYLES);
    // Row 2's left, right and middle edges are gone; its top is row 1's bottom line, which row 1 still draws
    assert.deepEqual(attributes(doc, 'borderSpec'), [[null, null], ['1', '1']]);
    assert.deepEqual(findingSummaries(parsed.findings), []);

    // Alone, the exception row draws nothing at all
    const alone = await convertBody(table([
        { tblPrEx: tblBorders(edges('nil', ...ALL_EDGES)), cells: ['A1', 'B1'] }
    ], bordered), STYLES);
    assert.equal(tableElement(alone.doc).getAttribute('border'), 'borderNone');

    // An exception sets only the edges it names: nil insideV leaves the row's other edges drawn
    const partial = await convertBody(table([
        { tblPrEx: tblBorders(edges('nil', 'insideV')), cells: ['A1', 'B1'] }
    ], bordered), STYLES);
    // A1: top, bottom, left (13); B1: top, right, bottom (7)
    assert.deepEqual(attributes(partial.doc, 'borderSpec'), [['13', '7']]);
});

test('a cell\'s own w:tcBorders still overrides its row\'s exception', async () => {
    const { doc } = await convertBody(table([
        { tblPrEx: tblBorders(edges('single', ...ALL_EDGES)), cells: [['A1', tcBorders(edges('nil', 'left', 'top', 'bottom'))], 'B1'] }
    ]), STYLES);
    // A1 keeps only its right edge (2), shared with B1, which draws all four
    assert.deepEqual(attributes(doc, 'borderSpec'), [['2', null]]);

    const drawn = await convertBody(table([
        { tblPrEx: tblBorders(edges('nil', ...ALL_EDGES)), cells: [['A1', tcBorders(edges('single', 'top'))], 'B1'] }
    ]), STYLES);
    assert.deepEqual(attributes(drawn.doc, 'borderSpec'), [['1', null]]);
    assert.deepEqual(attributes(drawn.doc, 'border'), [[null, 'borderNone']]);
});

test('an exception\'s border line is written like the table\'s, heaviest line included', async () => {
    const thick = '<w:top w:val="double" w:sz="12" w:space="0" w:color="FF0000"/>' +
        edges('single', 'left', 'bottom', 'right', 'insideH', 'insideV').replace(/w:val="single" w:sz="4"/g, 'w:val="double" w:sz="12"').replace(/w:color="auto"/g, 'w:color="FF0000"');
    const { doc, parsed } = await convertBody(table([
        { tblPrEx: tblBorders(thick), cells: ['A1'] }
    ]), STYLES);
    const [[cell]] = cellRows(doc);
    assert.equal(cell.getAttribute('borderStyle'), 'borderStyle-double');
    assert.equal(cell.getAttribute('borderWidth'), '1.5');
    assert.equal(cell.getAttribute('borderColor'), '-65536');
    assert.deepEqual(findingSummaries(parsed.findings), []);
});

test('an exception\'s alignment that moves the row is reported as tablePlacement at its first cell', async () => {
    const cases = [
        ['<w:jc w:val="center"/>', true],
        ['<w:jc w:val="right"/>', true],
        // Word reads an indent from the table's first row only
        ['<w:tblInd w:w="1440" w:type="dxa"/>', false],
        // Where the table already is: not moved
        ['<w:jc w:val="left"/>', false],
        ['<w:tblInd w:w="0" w:type="dxa"/>', false],
        ['<w:tblInd w:w="100" w:type="dxa"/>', false],
        ['<w:tblInd w:w="1440" w:type="pct"/>', false],
        // Not a placement exception
        ['<w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0"/>', false]
    ];
    for (const [tblPrEx, reported] of cases) {
        const { parsed, xml } = await convertBody(table([
            { cells: ['Davacı', 'Ali'] },
            { tblPrEx, cells: ['Harç', '500 TL'] }
        ]), STYLES);
        assert.deepEqual(occurrences(parsed, 'tablePlacement'), reported ? [{ example: 'Harç', location: cellAt(2, 1) }] : [], tblPrEx);
        assert.deepEqual(findingSummaries(parsed.findings).filter(f => f.code !== 'tablePlacement'), [], tblPrEx);
        assert.doesNotMatch(xml, /jc|tblInd|Indent="72/, tblPrEx);
    }

    // A row exception that puts a centred table's row back at the left margin is reported at the row too
    const centred = await convertBody(table([
        { cells: ['Davacı'] },
        { tblPrEx: '<w:jc w:val="left"/>', cells: ['Harç'] },
        { tblPrEx: '<w:jc w:val="center"/>', cells: ['Toplam'] }
    ], '<w:jc w:val="center"/>'), STYLES);
    assert.deepEqual(occurrences(centred.parsed, 'tablePlacement'), [
        { example: 'Harç', location: cellAt(2, 1) },
        { example: 'Davacı', location: cellAt(1, 1) }
    ]);
});

test('an exception\'s cell spacing or cell margins that differ from the table\'s are reported as cellLayout at its first cell', async () => {
    const cases = [
        ['<w:tblCellSpacing w:w="20" w:type="dxa"/>', '', true],
        [margins('tblCellMar', { left: 400, right: 400 }), '', true],
        // The table's own values, or Word's defaults
        ['<w:tblCellSpacing w:w="0" w:type="dxa"/>', '', false],
        [margins('tblCellMar', { top: 0, left: 108, bottom: 0, right: 108 }), '', false],
        [margins('tblCellMar', { left: 120 }), '', false],
        // The row's own w:trPr spacing wins over the exception's
        ['<w:tblCellSpacing w:w="20" w:type="dxa"/>', '<w:tblCellSpacing w:w="0" w:type="dxa"/>', false]
    ];
    for (const [tblPrEx, trPr, reported] of cases) {
        const { parsed } = await convertBody(table([
            { cells: ['Davacı', 'Ali'] },
            { tblPrEx, trPr, cells: ['Harç', '500 TL'] }
        ]), STYLES);
        assert.deepEqual(occurrences(parsed, 'cellLayout'), reported ? [{ example: 'Harç', location: cellAt(2, 1) }] : [], tblPrEx + trPr);
    }

    // Cells whose own margins win over the exception's on every side don't change
    const own = await convertBody(table([
        { tblPrEx: margins('tblCellMar', { left: 400 }), cells: [['Harç', margins('tcMar', { left: 108 })]] }
    ]), STYLES);
    assert.equal(finding(own.parsed, 'cellLayout'), undefined);
});

test('a filled row-exception or table shading is reported as tableShading only where effective cell spacing is nonzero, even when every cell has its own shading', async () => {
    const spacing = w => `<w:tblCellSpacing w:w="${w}" w:type="dxa"/>`;
    const plainRows = [{ cells: ['Davacı', 'Ali'] }, { cells: ['Harç', '500 TL'] }];
    const before = await convertBody(table(plainRows, spacing(40)), STYLES);

    // Zero cell spacing: Word draws neither table nor row shading (MS-OE376 2.1.148, MS-OI29500 2.1.142)
    const zeroRow = await convertBody(table([plainRows[0], { tblPrEx: shd('FFFF00'), cells: plainRows[1].cells }]), STYLES);
    assert.deepEqual(findingSummaries(zeroRow.parsed.findings), []);
    const zeroTable = await convertBody(table(plainRows, shd('FFFF00')), STYLES);
    assert.deepEqual(findingSummaries(zeroTable.parsed.findings), []);

    // Row exception shading with nonzero spacing, at the row's first cell; the UDF is as without it
    const row = await convertBody(table([plainRows[0], { tblPrEx: shd('FFFF00'), cells: plainRows[1].cells }], spacing(40)), STYLES);
    assert.deepEqual(occurrences(row.parsed, 'tableShading'), [{ example: 'Harç', location: cellAt(2, 1) }]);
    assert.equal(row.xml, before.xml);

    // Table-level shading with nonzero spacing, at the table's first cell; the UDF is as without it
    const whole = await convertBody(table(plainRows, spacing(40) + shd('FFFF00')), STYLES);
    assert.deepEqual(occurrences(whole.parsed, 'tableShading'), [{ example: 'Davacı', location: cellAt(1, 1) }]);
    assert.equal(whole.xml, before.xml);
    assert.doesNotMatch(whole.xml, /fillColor/);

    // No fill (or missing w:val): not reported even with nonzero spacing
    for (const unfilled of ['<w:shd w:val="clear" w:color="auto" w:fill="auto"/>', '<w:shd w:val="clear" w:color="auto"/>',
        '<w:shd w:val="nil" w:fill="FFFF00"/>', '<w:shd w:fill="FFFF00"/>']) {
        const rowUnfilled = await convertBody(table([plainRows[0], { tblPrEx: unfilled, cells: plainRows[1].cells }], spacing(40)), STYLES);
        assert.equal(finding(rowUnfilled.parsed, 'tableShading'), undefined, unfilled);
        const tableUnfilled = await convertBody(table(plainRows, spacing(40) + unfilled), STYLES);
        assert.equal(finding(tableUnfilled.parsed, 'tableShading'), undefined, unfilled);
    }

    // Nonzero spacing with every cell shaded: Word still draws the table/row fill in the gaps between cells
    const shadedCells = [['Davacı', shd('DDDDDD')], ['Ali', shd('DDDDDD')]];
    const gappedRow = await convertBody(table([{ tblPrEx: shd('FFFF00'), cells: shadedCells }], spacing(40) + shd('FFFF00')), STYLES);
    assert.deepEqual(occurrences(gappedRow.parsed, 'tableShading'), [{ example: 'Davacı', location: cellAt(1, 1) }]);
    assert.deepEqual(attributes(gappedRow.doc, 'fillColor'), [['-2236963', '-2236963']]);
    const gappedTable = await convertBody(table([{ cells: shadedCells }], spacing(40) + shd('FFFF00')), STYLES);
    assert.deepEqual(occurrences(gappedTable.parsed, 'tableShading'), [{ example: 'Davacı', location: cellAt(1, 1) }]);

    // Spacing resolved per row: w:trPr spacing 0 suppresses shading, w:tblPrEx spacing enables it
    const trZero = await convertBody(table([
        { trPr: spacing(0), tblPrEx: shd('FFFF00'), cells: ['Davacı'] }
    ], spacing(40) + shd('FFFF00')), STYLES);
    assert.equal(finding(trZero.parsed, 'tableShading'), undefined);

    // Explicit auto and pct spacing resolve to 0 at every level instead of inheriting positive spacing (MS-OI29500 2.1.153)
    const spacedStyle = NORMAL_TABLE + '<w:style w:type="table" w:styleId="Spaced"><w:name w:val="Spaced"/>' +
        `<w:tblPr>${spacing(40)}</w:tblPr></w:style>`;
    for (const type of ['auto', 'pct']) {
        const zeroType = `<w:tblCellSpacing w:w="500" w:type="${type}"/>`;
        const byTr = await convertBody(table([
            { trPr: zeroType, tblPrEx: shd('FFFF00'), cells: ['Davacı'] }
        ], spacing(40) + shd('FFFF00')), STYLES);
        assert.equal(finding(byTr.parsed, 'tableShading'), undefined, `trPr ${type}`);

        const byEx = await convertBody(table([
            { tblPrEx: zeroType + shd('FFFF00'), cells: ['Davacı'] }
        ], spacing(40) + shd('FFFF00')), STYLES);
        assert.equal(finding(byEx.parsed, 'tableShading'), undefined, `tblPrEx ${type}`);

        const byTbl = await convertBody(table([
            { cells: ['Davacı'] }
        ], `<w:tblStyle w:val="Spaced"/>${zeroType}${shd('FFFF00')}`), { styles: spacedStyle });
        assert.equal(finding(byTbl.parsed, 'tableShading'), undefined, `tblPr ${type}`);
    }

    const exSpacing = await convertBody(table([
        { cells: ['Davacı'] },
        { tblPrEx: spacing(40), cells: ['Harç'] }
    ], shd('FFFF00')), STYLES);
    assert.deepEqual(occurrences(exSpacing.parsed, 'tableShading'), [{ example: 'Davacı', location: cellAt(1, 1) }]);

    // A table whose only spaced row overrides shading with its own exception reports only the row's
    const rowsOnly = await convertBody(table([
        { trPr: spacing(0), cells: ['Davacı'] },
        { tblPrEx: shd('00FF00'), cells: ['Harç'] }
    ], spacing(40) + shd('FFFF00')), STYLES);
    assert.deepEqual(occurrences(rowsOnly.parsed, 'tableShading'), [{ example: 'Harç', location: cellAt(2, 1) }]);
});

test('a tracked change to a row\'s exceptions is reported as trackedChanges, and its old values aren\'t read', async () => {
    const { doc, parsed } = await convertBody(table([
        { cells: ['Davacı'] },
        {
            tblPrEx: '<w:tblPrExChange w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"><w:tblPrEx>' +
                tblBorders(edges('single', ...ALL_EDGES)) + shd('FF0000') + '<w:jc w:val="center"/></w:tblPrEx></w:tblPrExChange>',
            cells: ['Harç']
        }
    ]), STYLES);
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'trackedChanges', count: 1, examples: ['Harç'] }]);
    assert.deepEqual(occurrences(parsed, 'trackedChanges'), [{ example: 'Harç', location: cellAt(2, 1) }]);
    assert.equal(tableElement(doc).getAttribute('border'), 'borderNone');
});

test('a row deleted as a tracked change keeps its exceptions out of the table', async () => {
    const { doc, parsed } = await convertBody(table([
        { cells: ['Davacı'] },
        {
            tblPrEx: tblBorders(edges('single', ...ALL_EDGES)) + shd('FFFF00') + '<w:jc w:val="center"/>',
            trPr: '<w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/>',
            cells: ['Silinen']
        }
    ]), STYLES);
    assert.equal(tableElement(doc).getAttribute('border'), 'borderNone');
    assert.deepEqual(findingSummaries(parsed.findings).map(f => f.code), ['trackedChanges']);
});

test('a nested table\'s row exceptions apply to its cells and are reported at the outer cell', async () => {
    const inner = table([
        { cells: ['İç 1'] },
        { tblPrEx: tblBorders(edges('single', ...ALL_EDGES)) + '<w:tblCellSpacing w:w="40" w:type="dxa"/>' + shd('FFFF00'), cells: ['İç 2'] }
    ]);
    const { doc, parsed } = await convertBody(
        '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>' + p('Dış') + inner + p('') + '</w:tc></w:tr></w:tbl>',
        STYLES);
    const nested = doc.querySelector('elements table cell table');
    assert.equal(nested.getAttribute('border'), 'borderCell');
    assert.deepEqual([...nested.querySelectorAll('row')].map(row => [...row.querySelectorAll('cell')].map(cell => cell.getAttribute('borderSpec'))),
        [['4'], [null]]);
    assert.deepEqual(occurrences(parsed, 'tableShading'), [{ example: 'İç 2', location: cellAt(1, 1) }]);
});
