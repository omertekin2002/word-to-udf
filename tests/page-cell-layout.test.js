const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, findingSummaries } = require('./helpers');

// Page and cell layout Docs.md has no way to write: a section's vertical alignment of its text
// (w:sectPr/w:vAlign) and mirror margins (w:settings/w:mirrorMargins) give one document-level
// pageLayout note; fit text on a run (w:fitText) is a characterSpacing note; cell margins other than
// Word's default (w:tcMar, w:tblCellMar, through the table style chain), cell spacing
// (w:tblCellSpacing) and no-wrap or fit-text cells (w:noWrap, w:tcFitText) give one cellLayout note
// per table. Each is only reported: the UDF written is the same as without the property.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
// A table of one row per entry of rows, each { trPr, cells: [{ tcPr, text }] }
const table = ({ tblPr = '', rows }) => '<w:tbl>' +
    (tblPr ? `<w:tblPr>${tblPr}</w:tblPr>` : '') +
    `<w:tblGrid>${rows[0].cells.map(() => '<w:gridCol w:w="3000"/>').join('')}</w:tblGrid>` +
    rows.map(({ trPr = '', cells }) => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}` +
        cells.map(({ tcPr = '', text }) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${tcPr}</w:tcPr>${p(r(text))}</w:tc>`).join('') +
        '</w:tr>').join('') +
    '</w:tbl>';
// A one-row table of two cells, the second with the given w:tcPr content
const twoCells = ({ tblPr = '', trPr = '', tcPr = '' } = {}) =>
    table({ tblPr, rows: [{ trPr, cells: [{ text: 'Taraf' }, { tcPr, text: 'Davacı' }] }] });
const margins = (tag, sides) => `<w:${tag}>${Object.entries(sides).map(([side, w]) =>
    `<w:${side} w:w="${w}" w:type="dxa"/>`).join('')}</w:${tag}>`;
const tableStyle = (id, tblPr, basedOn = '', isDefault = false) =>
    `<w:style w:type="table"${isDefault ? ' w:default="1"' : ''} w:styleId="${id}"><w:name w:val="${id}"/>` +
    `${basedOn ? `<w:basedOn w:val="${basedOn}"/>` : ''}<w:tblPr>${tblPr}</w:tblPr></w:style>`;
// Word's own Normal Table style: its cell margins are the default, written out
const NORMAL_TABLE = tableStyle('TableNormal', '<w:tblInd w:w="0" w:type="dxa"/>' +
    margins('tblCellMar', { top: 0, left: 108, bottom: 0, right: 108 }), '', true);
const PAGE_MARGINS = (left, right) => `<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="${right}" w:bottom="1417" w:left="${left}" w:header="708" w:footer="708" w:gutter="0"/>`;

// The parser runs in its own realm; copy its values into this one so deepEqual can compare them
const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);
const occurrences = (parsed, code) => (finding(parsed, code) || { occurrences: [] }).occurrences;

const BODY = p(r('Dilekçe')) + p(r('Sonuç'));

test('a final section with its text centred vertically gives one document-level pageLayout note, and the UDF is unchanged', async () => {
    const before = await convertBody(BODY, { sectPr: PAGE_MARGINS(1417, 1417) });
    assert.deepEqual(findingSummaries(before.parsed.findings), []);
    for (const val of ['center', 'bottom', 'both']) {
        const { xml, parsed } = await convertBody(BODY, { sectPr: PAGE_MARGINS(1417, 1417) + `<w:vAlign w:val="${val}"/>` });
        assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'pageLayout', count: 1, examples: [] }], val);
        assert.deepEqual(occurrences(parsed, 'pageLayout'), [{ example: '', location: { kind: 'document' } }], val);
        assert.equal(xml, before.xml, val);
    }
});

test('an earlier section centred vertically is reported once too, with the final section\'s', async () => {
    const centred = '<w:sectPr><w:vAlign w:val="center"/></w:sectPr>';
    const { parsed } = await convertBody(p(r('Kapak'), centred) + p(r('Kapak 2'), centred) + BODY,
        { sectPr: '<w:vAlign w:val="bottom"/>' });
    assert.deepEqual(findingSummaries(parsed.findings).filter(f => f.code === 'pageLayout'),
        [{ code: 'pageLayout', count: 1, examples: [] }]);
});

test('top, a missing or unknown w:val, and no w:vAlign give no note', async () => {
    for (const vAlign of ['<w:vAlign w:val="top"/>', '<w:vAlign/>', '<w:vAlign w:val="middle"/>', '']) {
        const { parsed } = await convertBody(BODY, { sectPr: PAGE_MARGINS(1417, 1417) + vAlign });
        assert.deepEqual(findingSummaries(parsed.findings), [], vAlign);
    }
});

test('a section whose text runs down or up the page gives the note; horizontal text doesn\'t, under any name', async () => {
    for (const val of ['tbRl', 'btLr', 'rl']) {
        const { parsed } = await convertBody(BODY, { sectPr: PAGE_MARGINS(1417, 1417) + `<w:textDirection w:val="${val}"/>` });
        assert.deepEqual(plain(findingSummaries(parsed.findings)), [{ code: 'pageLayout', count: 1, examples: [] }], val);
    }
    for (const val of ['lrTb', 'tb', 'lrTbV', '']) {
        const { parsed } = await convertBody(BODY, { sectPr: PAGE_MARGINS(1417, 1417) + `<w:textDirection w:val="${val}"/>` });
        assert.deepEqual(plain(parsed.findings), [], val);
    }
});

test('a line grid much wider than the text\'s lines gives the note; Word\'s default pitch, and a grid near them, don\'t', async () => {
    const styles = '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>';
    const codes = async grid => plain(findingSummaries((await convertBody(BODY, { styles, sectPr: PAGE_MARGINS(1417, 1417) + grid })).parsed.findings))
        .map(({ code }) => code);
    assert.deepEqual(await codes('<w:docGrid w:type="lines" w:linePitch="600"/>'), ['pageLayout']);
    assert.deepEqual(await codes('<w:docGrid w:type="linesAndChars" w:linePitch="400"/>'), ['pageLayout']);
    for (const grid of ['<w:docGrid w:linePitch="600"/>', '<w:docGrid w:linePitch="360"/>', '<w:docGrid w:type="lines" w:linePitch="312"/>',
        '<w:docGrid w:type="default" w:linePitch="600"/>', '<w:docGrid w:type="lines"/>']) assert.deepEqual(await codes(grid), [], grid);
});

test('mirror margins with different left and right margins give one pageLayout note, and the UDF is unchanged', async () => {
    const sectPr = PAGE_MARGINS(1701, 1134);
    const before = await convertBody(BODY, { sectPr, settings: '' });
    const { xml, parsed } = await convertBody(BODY, { sectPr, settings: '<w:mirrorMargins/>' });
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'pageLayout', count: 1, examples: [] }]);
    assert.deepEqual(occurrences(parsed, 'pageLayout'), [{ example: '', location: { kind: 'document' } }]);
    assert.equal(xml, before.xml);

    // With a centred page as well: still one note
    const both = await convertBody(BODY, { sectPr: sectPr + '<w:vAlign w:val="center"/>', settings: '<w:mirrorMargins/>' });
    assert.deepEqual(findingSummaries(both.parsed.findings), [{ code: 'pageLayout', count: 1, examples: [] }]);
});

test('mirror margins that are off, or equal on both sides, give no note', async () => {
    const cases = [
        [PAGE_MARGINS(1417, 1417), '<w:mirrorMargins/>'],
        // The same width written in other units is equal
        [PAGE_MARGINS('2.5cm', 1417), '<w:mirrorMargins/>'],
        [PAGE_MARGINS(1701, 1134), '<w:mirrorMargins w:val="0"/>'],
        [PAGE_MARGINS(1701, 1134), '<w:mirrorMargins w:val="false"/>'],
        [PAGE_MARGINS(1701, 1134), ''],
        // No margins to compare
        ['', '<w:mirrorMargins/>']
    ];
    for (const [sectPr, settings] of cases) {
        const { parsed } = await convertBody(BODY, { sectPr, settings });
        assert.deepEqual(findingSummaries(parsed.findings), [], `${sectPr} ${settings}`);
    }
});

test('a gutter on the inside makes otherwise equal mirrored margins differ', async () => {
    const sectPr = '<w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:gutter="567"/>';
    const { parsed } = await convertBody(BODY, { sectPr, settings: '<w:mirrorMargins/>' });
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'pageLayout', count: 1, examples: [] }]);
});

test('fit text on a run is a characterSpacing note located at its paragraph, and the UDF is unchanged', async () => {
    const plainBody = p(r('Önce')) + p(r('DAVACI') + r(' : Ali')) + p(r('Sonra'));
    const before = await convertBody(plainBody);
    const { xml, parsed } = await convertBody(p(r('Önce')) + p(r('DAVACI', '<w:fitText w:val="2000" w:id="1"/>') + r(' : Ali')) + p(r('Sonra')));
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'characterSpacing', count: 1, examples: ['DAVACI : Ali'] }]);
    assert.deepEqual(occurrences(parsed, 'characterSpacing'),
        [{ example: 'DAVACI : Ali', location: { kind: 'paragraph', paragraph: 2 } }]);
    assert.equal(xml, before.xml);
});

test('fit text resolves through the character and paragraph styles, and a 0 width turns it off', async () => {
    const styles = '<w:style w:type="character" w:styleId="Sigdir"><w:name w:val="Sigdir"/><w:rPr><w:fitText w:val="1500" w:id="7"/></w:rPr></w:style>' +
        '<w:style w:type="paragraph" w:styleId="Baslik"><w:name w:val="Baslik"/><w:rPr><w:fitText w:val="3000" w:id="8"/></w:rPr></w:style>';
    const cases = [
        [p(r('VEKİLİ', '<w:rStyle w:val="Sigdir"/>')), true],
        [p(r('KONU'), '<w:pStyle w:val="Baslik"/>'), true],
        [p(r('KONU', '<w:fitText w:val="0" w:id="9"/>'), '<w:pStyle w:val="Baslik"/>'), false],
        [p(r('KONU', '<w:fitText w:val="geniş" w:id="9"/>')), false],
        [p(r('KONU', '<w:fitText w:id="9"/>')), false]
    ];
    for (const [body, reported] of cases) {
        const { parsed } = await convertBody(body, { styles });
        assert.deepEqual(plain(parsed.findings).map(f => f.code), reported ? ['characterSpacing'] : [], body);
    }
});

test('each cell layout reproduction gives one cellLayout note at the table\'s first cell, and the UDF is unchanged', async () => {
    const cases = [
        ['tcFitText', { tcPr: '<w:tcFitText/>' }],
        ['tcMar', { tcPr: margins('tcMar', { left: 720 }) }],
        ['tblCellMar', { tblPr: margins('tblCellMar', { left: 720 }) }],
        ['tblCellSpacing', { tblPr: '<w:tblCellSpacing w:w="100" w:type="dxa"/>' }],
        ['row tblCellSpacing', { trPr: '<w:tblCellSpacing w:w="100" w:type="dxa"/>' }],
        ['noWrap', { tcPr: '<w:noWrap/>' }],
        ['top margin', { tcPr: margins('tcMar', { top: 100 }) }],
        ['end margin', { tcPr: margins('tcMar', { end: 0 }) }]
    ];
    const plainTable = await convertBody(p(r('Önce')) + twoCells() + p(r('Sonra')));
    assert.deepEqual(findingSummaries(plainTable.parsed.findings), []);
    for (const [name, options] of cases) {
        const { xml, parsed } = await convertBody(p(r('Önce')) + twoCells(options) + p(r('Sonra')));
        assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'cellLayout', count: 1, examples: ['Taraf'] }], name);
        assert.deepEqual(occurrences(parsed, 'cellLayout'),
            [{ example: 'Taraf', location: { kind: 'cell', table: 1, row: 1, cell: 1 } }], name);
        assert.equal(xml, plainTable.xml, name);
    }
});

test('a table with several of them counts once; each affected table counts', async () => {
    const busy = twoCells({ tblPr: '<w:tblCellSpacing w:w="100" w:type="dxa"/>', tcPr: '<w:noWrap/><w:tcFitText/>' + margins('tcMar', { left: 720 }) });
    const { parsed } = await convertBody(busy + p(r('-')) + twoCells() + p(r('-')) + twoCells({ tcPr: '<w:noWrap/>' }));
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'cellLayout', count: 2, examples: ['Taraf'] }]);
    assert.deepEqual(occurrences(parsed, 'cellLayout').map(o => o.location),
        [{ kind: 'cell', table: 1, row: 1, cell: 1 }, { kind: 'cell', table: 3, row: 1, cell: 1 }]);
});

test('default margins, no spacing and options turned off give no note', async () => {
    const cases = [
        ['Normal Table margins', {}, NORMAL_TABLE],
        ['explicit default margins', { tblPr: margins('tblCellMar', { top: 0, left: 108, bottom: 0, right: 108 }) }],
        ['Word 2003 margins within 0.5 mm', { tblPr: margins('tblCellMar', { left: 115, right: 115 }) }],
        ['tcMar at the default', { tcPr: margins('tcMar', { start: 108, end: 108 }) }],
        ['nil top margin', { tcPr: '<w:tcMar><w:top w:w="300" w:type="nil"/></w:tcMar>' }],
        ['pct margin not read', { tcPr: '<w:tcMar><w:left w:w="5000" w:type="pct"/></w:tcMar>' }],
        ['cell spacing 0', { tblPr: '<w:tblCellSpacing w:w="0" w:type="dxa"/>' }],
        ['nil cell spacing', { tblPr: '<w:tblCellSpacing w:w="100" w:type="nil"/>' }],
        ['noWrap off', { tcPr: '<w:noWrap w:val="0"/>' }],
        ['tcFitText off', { tcPr: '<w:tcFitText w:val="false"/>' }],
        ['cell vAlign', { tcPr: '<w:vAlign w:val="center"/>' }]
    ];
    for (const [name, options, styles] of cases) {
        const { parsed } = await convertBody(twoCells(options), styles ? { styles } : undefined);
        assert.deepEqual(findingSummaries(parsed.findings), [], name);
    }
});

test('a row\'s own cell spacing of 0 overrides the table\'s', async () => {
    const tblPr = '<w:tblCellSpacing w:w="100" w:type="dxa"/>';
    const zero = '<w:tblCellSpacing w:w="0" w:type="dxa"/>';
    const { parsed } = await convertBody(table({ tblPr, rows: [{ trPr: zero, cells: [{ text: 'A' }] }, { trPr: zero, cells: [{ text: 'B' }] }] }));
    assert.deepEqual(findingSummaries(parsed.findings), []);
    const { parsed: oneRow } = await convertBody(table({ tblPr, rows: [{ trPr: zero, cells: [{ text: 'A' }] }, { cells: [{ text: 'B' }] }] }));
    assert.deepEqual(findingSummaries(oneRow.findings), [{ code: 'cellLayout', count: 1, examples: ['A'] }]);
});

test('cell margins and spacing a table style sets, through w:basedOn, are reported like direct ones', async () => {
    const styles = NORMAL_TABLE +
        tableStyle('GenisKenar', margins('tblCellMar', { left: 720, right: 720 })) +
        tableStyle('GenisKenarAlt', '', 'GenisKenar') +
        tableStyle('Aralikli', '<w:tblCellSpacing w:w="60" w:type="dxa"/>') +
        tableStyle('AralikliAlt', '', 'Aralikli');
    for (const id of ['GenisKenar', 'GenisKenarAlt', 'Aralikli', 'AralikliAlt']) {
        const { parsed } = await convertBody(twoCells({ tblPr: `<w:tblStyle w:val="${id}"/>` }), { styles });
        assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'cellLayout', count: 1, examples: ['Taraf'] }], id);
    }

    // The table's own margins override the style's, and a cell's own override both
    const atDefault = margins('tblCellMar', { left: 108, right: 108 });
    const own = await convertBody(twoCells({ tblPr: `<w:tblStyle w:val="GenisKenarAlt"/>${atDefault}` }), { styles });
    assert.deepEqual(findingSummaries(own.parsed.findings), []);
    const cellDefault = margins('tcMar', { left: 108, right: 108 });
    const cells = table({ tblPr: '<w:tblStyle w:val="GenisKenar"/>', rows: [{ cells: [{ tcPr: cellDefault, text: 'A' }, { tcPr: cellDefault, text: 'B' }] }] });
    assert.deepEqual(findingSummaries((await convertBody(cells, { styles })).parsed.findings), []);
    // Only one side overridden: the other still differs
    const half = table({ tblPr: '<w:tblStyle w:val="GenisKenar"/>', rows: [{ cells: [{ tcPr: margins('tcMar', { left: 108 }), text: 'A' }] }] });
    assert.deepEqual(findingSummaries((await convertBody(half, { styles })).parsed.findings), [{ code: 'cellLayout', count: 1, examples: ['A'] }]);
    // A table's own non-default margins with a cell overriding them at the default: no note for that cell
    const tableWide = table({ tblPr: margins('tblCellMar', { left: 720 }),
        rows: [{ cells: [{ tcPr: margins('tcMar', { left: 108 }), text: 'A' }] }] });
    assert.deepEqual(findingSummaries((await convertBody(tableWide)).parsed.findings), []);
});

test('a cell in a nested table is reported at the outer cell that holds it', async () => {
    const inner = twoCells({ tcPr: '<w:noWrap/>' });
    const outer = '<w:tbl><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc>' +
        `<w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${p(r('Dış'))}${inner}${p('')}</w:tc></w:tr></w:tbl>`;
    const { parsed } = await convertBody(outer);
    assert.deepEqual(findingSummaries(parsed.findings).filter(f => f.code === 'cellLayout'),
        [{ code: 'cellLayout', count: 1, examples: ['Taraf'] }]);
    assert.deepEqual(occurrences(parsed, 'cellLayout').map(o => o.location), [{ kind: 'cell', table: 1, row: 1, cell: 1 }]);
});

test('cell margins and options a table style\'s w:tcPr sets are reported, and a cell\'s own setting overrides them', async () => {
    const cellStyle = (id, tcPr) => `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/><w:tcPr>${tcPr}</w:tcPr></w:style>`;
    const styles = NORMAL_TABLE +
        cellStyle('UstBosluk', margins('tcMar', { top: 720 })) +
        cellStyle('Kaydirmaz', '<w:noWrap/>') +
        cellStyle('Sigdir', '<w:tcFitText/>') +
        tableStyle('KaydirmazAlt', '', 'Kaydirmaz');
    for (const id of ['UstBosluk', 'Kaydirmaz', 'Sigdir', 'KaydirmazAlt']) {
        const { parsed } = await convertBody(twoCells({ tblPr: `<w:tblStyle w:val="${id}"/>` }), { styles });
        assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'cellLayout', count: 1, examples: ['Taraf'] }], id);
    }
    const cells = (id, tcPr) => table({ tblPr: `<w:tblStyle w:val="${id}"/>`,
        rows: [{ cells: [{ tcPr, text: 'A' }, { tcPr, text: 'B' }] }] });
    for (const [id, tcPr] of [['UstBosluk', margins('tcMar', { top: 0 })], ['Kaydirmaz', '<w:noWrap w:val="0"/>'],
        ['Sigdir', '<w:tcFitText w:val="0"/>']]) {
        const { parsed } = await convertBody(cells(id, tcPr), { styles });
        assert.deepEqual(findingSummaries(parsed.findings), [], id);
    }
});

test('no-wrap is not reported in a fixed-layout table, where Word ignores it; fit text still is', async () => {
    const fixed = '<w:tblLayout w:type="fixed"/>';
    assert.deepEqual(findingSummaries((await convertBody(twoCells({ tblPr: fixed, tcPr: '<w:noWrap/>' }))).parsed.findings), []);
    assert.deepEqual(findingSummaries((await convertBody(twoCells({ tblPr: '<w:tblLayout w:type="autofit"/>', tcPr: '<w:noWrap/>' }))).parsed.findings),
        [{ code: 'cellLayout', count: 1, examples: ['Taraf'] }]);
    assert.deepEqual(findingSummaries((await convertBody(twoCells({ tblPr: fixed, tcPr: '<w:tcFitText/>' }))).parsed.findings),
        [{ code: 'cellLayout', count: 1, examples: ['Taraf'] }]);
    // A fixed layout from the table style counts, and the table's own autofit overrides it
    const styles = tableStyle('Sabit', fixed);
    assert.deepEqual(findingSummaries((await convertBody(twoCells({ tblPr: '<w:tblStyle w:val="Sabit"/>', tcPr: '<w:noWrap/>' }), { styles })).parsed.findings), []);
    assert.deepEqual(findingSummaries((await convertBody(twoCells({ tblPr: '<w:tblStyle w:val="Sabit"/><w:tblLayout w:type="autofit"/>', tcPr: '<w:noWrap/>' }), { styles })).parsed.findings),
        [{ code: 'cellLayout', count: 1, examples: ['Taraf'] }]);
});
