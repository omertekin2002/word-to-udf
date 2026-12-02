const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

// A table style's whole-table paragraph properties (its direct w:pPr, ECMA-376 17.7.6) apply to
// the paragraphs in its cells, between the document defaults and the paragraph style chain
// (17.7.2). Word's Insert Table uses Table Grid, which in the default template sets no space
// after and single line spacing, so a row is one line tall.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const pStyle = id => `<w:pStyle w:val="${id}"/>`;

// Word's default template: the spacing is in the document defaults, Normal sets none
const DOC_DEFAULTS = '<w:docDefaults><w:pPrDefault><w:pPr>' +
    '<w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>';
const NORMAL = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
const TABLE_GRID_PPR = '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>';
const tableStyle = (id, pPr, { basedOn = null, isDefault = false, extra = '' } = {}) =>
    `<w:style w:type="table"${isDefault ? ' w:default="1"' : ''} w:styleId="${id}"><w:name w:val="${id}"/>` +
    (basedOn ? `<w:basedOn w:val="${basedOn}"/>` : '') + (pPr ? `<w:pPr>${pPr}</w:pPr>` : '') + extra + '</w:style>';
const paragraphStyle = (id, pPr) =>
    `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/><w:basedOn w:val="Normal"/><w:pPr>${pPr}</w:pPr></w:style>`;
const NORMAL_TABLE = tableStyle('TableNormal', '', { isDefault: true });
const TABLE_GRID = tableStyle('TableGrid', TABLE_GRID_PPR, { basedOn: 'TableNormal' });
const STYLES = DOC_DEFAULTS + NORMAL + NORMAL_TABLE + TABLE_GRID;

const tbl = (rows, styleId = 'TableGrid') =>
    `<w:tbl><w:tblPr>${styleId ? `<w:tblStyle w:val="${styleId}"/>` : ''}</w:tblPr>` +
    '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
    rows.map(cells => `<w:tr>${cells.map(cell => `<w:tc>${cell}</w:tc>`).join('')}</w:tr>`).join('') + '</w:tbl>';
const cellTexts = [['Alacaklı', 'Tutar'], ['Ali', '1.000 TL'], ['Veli', '2.000 TL']];
const table3x2 = styleId => tbl(cellTexts.map(row => row.map(text => p(r(text)))), styleId);

/** The one UDF paragraph holding this text */
function paragraphOf(doc, content, text) {
    const found = [...doc.querySelectorAll('content[startOffset]')]
        .filter(el => textOf(el, content) === text)
        .map(el => el.closest('paragraph'));
    assert.equal(found.length, 1, `${JSON.stringify(text)} is held by ${found.length} paragraphs`);
    return found[0];
}

/** The listed attributes of each text's paragraph (null when absent) */
function attributes(result, texts, names = ['SpaceAbove', 'SpaceBelow', 'LineSpacing']) {
    return texts.map(text => {
        const paragraph = paragraphOf(result.doc, result.content, text);
        return names.map(name => paragraph.getAttribute(name));
    });
}

const SINGLE = [null, null, null];
const DEFAULTS = [null, '8.0', '0.08'];

test('Table Grid cells get no space after and single line spacing; body paragraphs keep the defaults', async () => {
    const result = await convertBody(p(r('Önce')) + table3x2('TableGrid') + p(r('Sonra')), { styles: STYLES });

    assert.deepEqual(attributes(result, ['Önce', 'Sonra']), [DEFAULTS, DEFAULTS]);
    assert.deepEqual(attributes(result, cellTexts.flat()), cellTexts.flat().map(() => SINGLE));
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('a table style based on Table Grid inherits its spacing; a child style\'s own spacing wins', async () => {
    const inherits = tableStyle('Inherits', '', { basedOn: 'TableGrid' });
    const own = tableStyle('Own', '<w:spacing w:after="120"/>', { basedOn: 'TableGrid' });
    const result = await convertBody(
        tbl([[p(r('Miras')), p(r('Miras2'))]], 'Inherits') + tbl([[p(r('Kendi')), p(r('Kendi2'))]], 'Own'),
        { styles: STYLES + inherits + own });

    assert.deepEqual(attributes(result, ['Miras', 'Miras2']), [SINGLE, SINGLE]);
    // w:after from the child, the line height from Table Grid
    assert.deepEqual(attributes(result, ['Kendi', 'Kendi2']), [[null, '6.0', null], [null, '6.0', null]]);
});

test('a table without w:tblStyle takes the default table style\'s paragraph properties', async () => {
    const styles = DOC_DEFAULTS + NORMAL + tableStyle('Plain', TABLE_GRID_PPR, { isDefault: true });
    const result = await convertBody(p(r('Önce')) + table3x2(null), { styles });

    assert.deepEqual(attributes(result, ['Önce']), [DEFAULTS]);
    assert.deepEqual(attributes(result, cellTexts.flat()), cellTexts.flat().map(() => SINGLE));
});

test('a table naming a missing style takes the default table style, as for borders', async () => {
    const styles = DOC_DEFAULTS + NORMAL + tableStyle('Plain', TABLE_GRID_PPR, { isDefault: true });
    const result = await convertBody(tbl([[p(r('Hücre')), p(r('Hücre2'))]], 'Missing'), { styles });

    assert.deepEqual(attributes(result, ['Hücre', 'Hücre2']), [SINGLE, SINGLE]);
});

test('a cell paragraph\'s own paragraph style wins over the table style, and its own w:pPr over both', async () => {
    const styles = STYLES + paragraphStyle('Wide', '<w:spacing w:before="60" w:after="240" w:line="360" w:lineRule="auto"/>');
    const result = await convertBody(tbl([
        [p(r('Stilli'), pStyle('Wide')), p(r('Doğrudan'), pStyle('Wide') + '<w:spacing w:after="40" w:line="240"/>')],
        [p(r('Yalın')), p(r('Yalın doğrudan'), '<w:spacing w:before="20"/>')]
    ]), { styles });

    assert.deepEqual(attributes(result, ['Stilli', 'Doğrudan', 'Yalın', 'Yalın doğrudan']), [
        ['3.0', '12.0', '0.5'],
        ['3.0', '2.0', null],
        SINGLE,
        ['1.0', null, null]
    ]);
});

test('a table style\'s alignment and indents apply to its cells; its tab stops add to the other layers\'', async () => {
    const styles = '<w:docDefaults><w:pPrDefault><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs>' +
        '</w:pPr></w:pPrDefault></w:docDefaults>' + NORMAL +
        tableStyle('Laid', '<w:tabs><w:tab w:val="right" w:pos="2880"/></w:tabs><w:ind w:left="200" w:right="100" w:firstLine="140"/><w:jc w:val="center"/>') +
        paragraphStyle('Tabbed', '<w:tabs><w:tab w:val="clear" w:pos="720"/><w:tab w:val="left" w:pos="1440"/></w:tabs>');
    const result = await convertBody(
        p(r('Gövde')) + tbl([[p(r('Ortada')), p(r('Sağda'), pStyle('Tabbed') + '<w:jc w:val="right"/>')]], 'Laid'),
        { styles });
    const names = ['Alignment', 'LeftIndent', 'RightIndent', 'FirstLineIndent', 'TabSet'];

    assert.deepEqual(attributes(result, ['Gövde', 'Ortada', 'Sağda'], names), [
        ['0', '0.0', '0.0', null, '36.0:0:0'],
        ['1', '10.0', '5.0', '7.0', '36.0:0:0,144.0:2:0'],
        ['2', '10.0', '5.0', '7.0', '72.0:0:0,144.0:2:0']
    ]);
});

test('a nested table uses its own style; the outer cell\'s later paragraphs get the outer style again', async () => {
    const styles = STYLES + tableStyle('Inner', '<w:spacing w:after="80" w:line="360" w:lineRule="auto"/>');
    const inner = tbl([[p(r('İç')), p(r('İç2'))]], 'Inner');
    const result = await convertBody(
        tbl([[p(r('Dış önce')) + inner + p(r('Dış sonra')), p(r('Yan'))]]) + p(r('Gövde')),
        { styles });

    assert.deepEqual(attributes(result, ['Dış önce', 'İç', 'İç2', 'Dış sonra', 'Yan', 'Gövde']), [
        SINGLE,
        [null, '4.0', '0.5'],
        [null, '4.0', '0.5'],
        SINGLE,
        SINGLE,
        DEFAULTS
    ]);
});

test('a text box anchored in a cell is a story of its own: the table style doesn\'t reach it', async () => {
    const textBox = inner => '<w:r><w:pict><v:shape><v:textbox><w:txbxContent>' + inner +
        '</w:txbxContent></v:textbox></v:shape></w:pict></w:r>';
    const result = await convertBody(
        tbl([[p(r('Hücre') + textBox(p(r('Kutu')))) + p(r('Hücre sonra')), p(r('Yan'))]]),
        { styles: STYLES });

    assert.deepEqual(attributes(result, ['Hücre', 'Kutu', 'Hücre sonra']), [SINGLE, DEFAULTS, SINGLE]);
});

test('a conditional format\'s paragraph properties (w:tblStylePr/w:pPr) layer over the table style\'s in the cells it covers', async () => {
    const styles = DOC_DEFAULTS + NORMAL + tableStyle('Banded', TABLE_GRID_PPR, {
        extra: '<w:tblStylePr w:type="firstRow"><w:pPr><w:spacing w:after="400"/><w:jc w:val="center"/></w:pPr></w:tblStylePr>'
    });
    const result = await convertBody(tbl([[p(r('Başlık')), p(r('Başlık2'), '<w:jc w:val="right"/>')], [p(r('Satır')), p(r('Satır2'))]], 'Banded'),
        { styles });

    // The header row is centred with 20 pt below; the table style's single line spacing stays;
    // a paragraph's own w:jc still wins; the body row keeps the whole-table layer
    assert.deepEqual(attributes(result, ['Başlık', 'Başlık2', 'Satır'], ['Alignment', 'SpaceBelow', 'LineSpacing']), [
        ['1', '20.0', null],
        ['2', '20.0', null],
        ['0', null, null]
    ]);
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('a table style\'s paragraph border and shading are reported for its cells, as a paragraph style\'s are', async () => {
    const styles = DOC_DEFAULTS + NORMAL + tableStyle('Boxed',
        '<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="auto"/></w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>');
    const result = await convertBody(tbl([[p(r('Kutulu')), p(r('Açık'), '<w:pBdr><w:bottom w:val="nil"/></w:pBdr><w:shd w:val="clear" w:fill="auto"/>')]], 'Boxed'),
        { styles });
    const codes = Object.fromEntries(findingSummaries(result.parsed.findings).map(({ code, examples }) => [code, examples]));

    assert.deepEqual(codes.paragraphBorders, ['Kutulu']);
    assert.deepEqual(codes.paragraphShading, ['Kutulu']);
});

test('without a styles part, cells keep no table layer', async () => {
    const result = await convertBody(table3x2('TableGrid'));
    assert.deepEqual(attributes(result, cellTexts.flat()), cellTexts.flat().map(() => SINGLE));
});
