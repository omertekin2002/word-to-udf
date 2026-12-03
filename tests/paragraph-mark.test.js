const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf } = require('./helpers');

// An empty paragraph is as high as its paragraph mark, whose font and size resolve as a run's do:
// document defaults, the table style in a cell, the paragraph style chain, then the mark's own
// w:pPr/w:rPr. A line break is as high as the run it is in. Both are written in that font and size.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const mark = rPr => `<w:rPr>${rPr}</w:rPr>`;
const pStyle = id => `<w:pStyle w:val="${id}"/>`;
const docDefaults = rPr => `<w:docDefaults><w:rPrDefault><w:rPr>${rPr}</w:rPr></w:rPrDefault></w:docDefaults>`;
const style = (type, id, rPr, more = '') =>
    `<w:style w:type="${type}" w:styleId="${id}"><w:name w:val="${id}"/>${more}<w:rPr>${rPr}</w:rPr></w:style>`;
const NORMAL = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';

// Word's default template: Calibri 11 in w:docDefaults
const CALIBRI_11 = docDefaults('<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/>') + NORMAL;

const tbl = (cells, tblPr = '') => `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid>` +
    cells.map(() => '<w:gridCol w:w="4000"/>').join('') + '</w:tblGrid>' +
    `<w:tr>${cells.map(inner => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`).join('')}</w:tr></w:tbl>`;
const header = inner => ({ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner });
const headerRef = '<w:headerReference w:type="default" r:id="rIdHeader1"/>';

/** [family, size] of every <content> covering exactly this text, in document order, under a selector */
function fontsOf({ doc, content }, text, scope = 'elements') {
    return [...doc.querySelectorAll(`${scope} content[startOffset]`)]
        .filter(el => textOf(el, content) === text)
        .map(el => [el.getAttribute('family'), el.getAttribute('size')]);
}

const EMPTY = '​';

test('an empty paragraph in a Calibri 11 document is written in Calibri 11, not Times New Roman 12', async () => {
    const result = await convertBody(p(r('DAVACI')) + '<w:p/>' + p(r('DAVALI')), { styles: CALIBRI_11 });
    assert.deepEqual(fontsOf(result, 'DAVACI'), [['Calibri', '11']]);
    assert.deepEqual(fontsOf(result, EMPTY), [['Calibri', '11']]);
});

test('the mark\'s own w:rPr wins over the paragraph style, which wins over w:docDefaults', async () => {
    const styles = CALIBRI_11 + style('paragraph', 'Baslik', '<w:rFonts w:ascii="Cambria"/><w:sz w:val="28"/>', '<w:basedOn w:val="Normal"/>');
    const cases = [
        // A 6 pt spacer line
        [mark('<w:sz w:val="12"/>'), ['Calibri', '6']],
        [mark('<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>'), ['Arial', '11']],
        // A 14 pt heading style
        [pStyle('Baslik'), ['Cambria', '14']],
        [pStyle('Baslik') + mark('<w:sz w:val="12"/>'), ['Cambria', '6']],
        [pStyle('Baslik') + mark('<w:rFonts w:ascii="Arial"/>'), ['Arial', '14']]
    ];
    for (const [pPr, expected] of cases) {
        const result = await convertBody(p(r('Metin')) + p('', pPr), { styles });
        assert.deepEqual(fontsOf(result, EMPTY), [expected], pPr);
    }
});

test('a character style (w:rStyle) on the mark applies, as on a run', async () => {
    const styles = CALIBRI_11 + style('character', 'Kucuk', '<w:sz w:val="16"/>');
    const result = await convertBody(p('', mark('<w:rStyle w:val="Kucuk"/>')), { styles });
    assert.deepEqual(fontsOf(result, EMPTY), [['Calibri', '8']]);
});

test('a theme font on the mark resolves through the theme part', async () => {
    const result = await convertBody(p('', mark('<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/>')),
        { styles: CALIBRI_11, theme: { major: 'Calibri Light', minor: 'Calibri' } });
    assert.deepEqual(fontsOf(result, EMPTY), [['Calibri Light', '11']]);
});

test('an empty paragraph in a table cell resolves its mark the same way, through the table style', async () => {
    const tableStyle = '<w:style w:type="table" w:styleId="Kucuk"><w:name w:val="Kucuk"/>' +
        '<w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="20"/></w:rPr></w:style>';
    const plain = await convertBody(tbl([p(r('Dolu')) + '<w:p/>', p('', mark('<w:sz w:val="12"/>'))]), { styles: CALIBRI_11 });
    assert.deepEqual(fontsOf(plain, ' ', 'cell'), [['Calibri', '11'], ['Calibri', '6']]);

    const styled = await convertBody(tbl([p(r('Dolu')) + '<w:p/>', p('', mark('<w:sz w:val="12"/>'))], '<w:tblStyle w:val="Kucuk"/>'),
        { styles: CALIBRI_11 + tableStyle });
    assert.deepEqual(fontsOf(styled, 'Dolu', 'cell'), [['Arial', '10']]);
    assert.deepEqual(fontsOf(styled, ' ', 'cell'), [['Arial', '10'], ['Arial', '6']]);
});

test('a line break (w:br, w:cr) is written in its run\'s font and size', async () => {
    const result = await convertBody(
        p('<w:r><w:t>Satır 1</w:t><w:br/><w:t>Satır 2</w:t><w:cr/><w:t>Satır 3</w:t></w:r>') +
        p('<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="16"/></w:rPr><w:t>Küçük</w:t><w:br/></w:r>'),
        { styles: CALIBRI_11 });
    assert.deepEqual(fontsOf(result, 'Satır 1'), [['Calibri', '11']]);
    assert.deepEqual(fontsOf(result, '\n'), [['Calibri', '11'], ['Calibri', '11'], ['Arial', '8']]);
});

test('a page break written as a line break in a table cell takes its run\'s font and size', async () => {
    const result = await convertBody(tbl([p('<w:r><w:t>Önce</w:t><w:br w:type="page"/><w:t>Sonra</w:t></w:r>')]), { styles: CALIBRI_11 });
    assert.deepEqual(fontsOf(result, '\n', 'cell'), [['Calibri', '11']]);
});

test('a header\'s empty paragraphs and line breaks follow the same rules', async () => {
    const result = await convertBody(p(r('Gövde')), {
        styles: CALIBRI_11,
        sectPr: headerRef,
        parts: [header(p('<w:r><w:t>Üst</w:t><w:br/><w:t>bilgi</w:t></w:r>') + p('', mark('<w:sz w:val="12"/>')))]
    });
    assert.deepEqual(fontsOf(result, '\n', 'header'), [['Calibri', '11']]);
    assert.deepEqual(fontsOf(result, EMPTY, 'header'), [['Calibri', '6']]);
});

test('a line break in a footnote takes the note text\'s size', async () => {
    const result = await convertBody(p(r('A') + '<w:r><w:footnoteReference w:id="1"/></w:r>'), {
        footnotes: { 1: p('<w:r><w:footnoteRef/></w:r>' + r('Karar') + '<w:r><w:br/></w:r>' + r('E. 2020/1')) }
    });
    // The first newline is the notes section's empty line before the separator, which stays 12 pt
    assert.deepEqual(fontsOf(result, '\n'), [['Times New Roman', '12'], ['Times New Roman', '10']]);
});

test('a document with no styles keeps Times New Roman 12 on its empty paragraphs and line breaks', async () => {
    const result = await convertBody(
        p(r('Bir')) + '<w:p/>' + p('<w:r><w:t>İki</w:t><w:br/><w:t>Üç</w:t></w:r>') + tbl(['<w:p/>']));
    assert.deepEqual(fontsOf(result, EMPTY), [['Times New Roman', '12']]);
    assert.deepEqual(fontsOf(result, '\n'), [['Times New Roman', '12']]);
    assert.deepEqual(fontsOf(result, ' ', 'cell'), [['Times New Roman', '12']]);
});

test('a parsed paragraph or break without a resolved font falls back to Times New Roman 12', async () => {
    const { UdfGenerator } = require('./helpers').loadConverter();
    const JSZip = require('jszip');
    const blob = await new UdfGenerator().generate({
        elements: [
            { type: 'paragraph', alignment: 'left', numbering: null, runs: [] },
            { type: 'paragraph', alignment: 'left', numbering: null, runs: [{ type: 'text', text: 'A', fontFamily: 'Arial' }, { type: 'break' }, { type: 'text', text: 'B', fontFamily: 'Arial' }] }
        ]
    });
    const xml = await (await JSZip.loadAsync(await blob.arrayBuffer())).file('content.xml').async('string');
    // The empty paragraph's placeholder and the line break; the text is Arial
    assert.equal((xml.match(/<content [^>]*family="Times New Roman" size="12"/g) || []).length, 2);
});
