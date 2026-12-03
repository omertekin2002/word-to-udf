const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { convertBody, textOf } = require('./helpers');

// Word draws text whose color is automatic (no w:color, or w:color w:val="auto") black, except on a
// dark background, where it draws it white. The background is the run's own highlighting or
// shading if it has one, else the fill of the table cell it sits in (direct, table style,
// conditional or patterned), else, for a nested table's cell with no fill, its parent cell's.
// Such text is written with foreground white (-1); an explicit color is written as it is.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const shd = (val, color, fill) => `<w:shd w:val="${val}" w:color="${color}" w:fill="${fill}"/>`;
// A table of rows of cells, each [content, tcPr], with an optional w:tblPr
const table = (rows, tblPr = '') => '<w:tbl>' + (tblPr ? `<w:tblPr>${tblPr}</w:tblPr>` : '') +
    '<w:tblGrid>' + rows[0].map(() => '<w:gridCol w:w="2000"/>').join('') + '</w:tblGrid>' +
    rows.map(cells => '<w:tr>' + cells.map(([content, tcPr = '']) =>
        `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${tcPr}</w:tcPr>${content}</w:tc>`).join('') + '</w:tr>').join('') +
    '</w:tbl>';
const NORMAL = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
const NAVY = shd('clear', 'auto', '1F3864');
const WHITE = '-1';

/** The one <content> holding this text */
function contentOf({ doc, content }, text) {
    const found = [...doc.querySelectorAll('content[startOffset]')].filter(el => textOf(el, content) === text);
    assert.equal(found.length, 1, `${JSON.stringify(text)} is held by ${found.length} content elements`);
    return found[0];
}

/** The foreground of each text's <content> (null when absent) */
const foregrounds = (result, texts) => texts.map(text => contentOf(result, text).getAttribute('foreground'));

test('auto-color text in a dark cell is white: direct shading, table style shading and a pct80 auto/auto pattern', async () => {
    const styles = NORMAL +
        '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style>' +
        '<w:style w:type="table" w:styleId="Lacivert"><w:name w:val="Lacivert"/><w:basedOn w:val="TableNormal"/>' +
        `<w:tcPr>${NAVY}</w:tcPr></w:style>`;
    const result = await convertBody(
        table([[[p(r('Alacak kalemi')), NAVY], [p(r('Oto renk', '<w:color w:val="auto"/>')), NAVY],
            [p(r('Yüzde seksen')), shd('pct80', 'auto', 'auto')]]]) +
        table([[[p(r('Stilden'))]]], '<w:tblStyle w:val="Lacivert"/>'),
        { styles });

    assert.deepEqual(foregrounds(result, ['Alacak kalemi', 'Oto renk', 'Yüzde seksen', 'Stilden']),
        [WHITE, WHITE, WHITE, WHITE]);
    // The fills themselves are written as before
    assert.equal(contentOf(result, 'Yüzde seksen').closest('cell').getAttribute('fillColor'), '-13421773');
    assert.equal(contentOf(result, 'Stilden').closest('cell').getAttribute('fillColor'), '-14731164');
});

test('a conditional (first row) dark fill from the table style makes its auto-color text white, and only its', async () => {
    const styles = NORMAL +
        '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style>' +
        '<w:style w:type="table" w:styleId="Baslikli"><w:name w:val="Baslikli"/><w:basedOn w:val="TableNormal"/>' +
        `<w:tblStylePr w:type="firstRow"><w:tcPr>${NAVY}</w:tcPr></w:tblStylePr></w:style>`;
    const look = '<w:tblStyle w:val="Baslikli"/><w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/>';
    const result = await convertBody(table([[[p(r('Tutar'))]], [[p(r('1.000 TL'))]]], look), { styles });

    assert.deepEqual(foregrounds(result, ['Tutar', '1.000 TL']), [WHITE, null]);
});

test('auto-color text with black or dark blue highlighting or black run shading is white, inside or outside a table', async () => {
    const runs = suffix => r(`Siyah${suffix}`, '<w:highlight w:val="black"/>') +
        r(`Lacivert${suffix}`, '<w:highlight w:val="darkBlue"/>') +
        r(`Gölge${suffix}`, '<w:shd w:val="clear" w:color="auto" w:fill="000000"/>');
    const result = await convertBody(p(runs('')) + table([[[p(runs(' hücre'))]]]));

    assert.deepEqual(
        foregrounds(result, ['Siyah', 'Lacivert', 'Gölge', 'Siyah hücre', 'Lacivert hücre', 'Gölge hücre']),
        [WHITE, WHITE, WHITE, WHITE, WHITE, WHITE]);
    assert.equal(contentOf(result, 'Lacivert').getAttribute('background'), '-16777088');
});

test('a run with its own light background in a dark cell keeps no foreground: its own background wins', async () => {
    const result = await convertBody(table([[[p(r('Sarı', '<w:highlight w:val="yellow"/>') +
        r('Açık gölge', '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>') + r('Koyu')), NAVY]]]));

    assert.deepEqual(foregrounds(result, ['Sarı', 'Açık gölge', 'Koyu']), [null, null, WHITE]);
});

test('a nested cell with no fill of its own inside a dark cell is written white; a light nested fill is not', async () => {
    const nested = table([[[p(r('İç hücre'))], [p(r('İç açık')), shd('clear', 'auto', 'FFFF00')]]]);
    const result = await convertBody(table([[[p(r('Dış hücre')) + nested + p(''), NAVY]]]));

    assert.deepEqual(foregrounds(result, ['Dış hücre', 'İç hücre', 'İç açık']), [WHITE, WHITE, null]);
    // The nested cell still writes no fill of its own
    assert.equal(contentOf(result, 'İç hücre').closest('cell').getAttribute('fillColor'), null);
});

test('auto-color text on light fills or no fill is written exactly as before', async () => {
    const result = await convertBody(
        table([[[p(r('Gri')), shd('clear', 'auto', 'D9D9D9')], [p(r('Sarı')), shd('clear', 'auto', 'FFFF00')],
            [p(r('Beyaz')), shd('clear', 'auto', 'FFFFFF')], [p(r('Dolgusuz'))], [p(r('Oto')), shd('clear', 'auto', 'auto')]]]) +
        p(r('Gövde')));

    assert.deepEqual(foregrounds(result, ['Gri', 'Sarı', 'Beyaz', 'Dolgusuz', 'Oto', 'Gövde']),
        [null, null, null, null, null, null]);
});

test('text with an explicit color keeps it, whatever the background', async () => {
    const result = await convertBody(
        table([[[p(r('Siyah', '<w:color w:val="000000"/>') + r('Beyaz', '<w:color w:val="FFFFFF"/>')), NAVY],
            [p(r('Açıkta beyaz', '<w:color w:val="FFFFFF"/>') + r('Açıkta siyah', '<w:color w:val="000000"/>'))]]]) +
        p(r('Vurguda siyah', '<w:color w:val="000000"/><w:highlight w:val="black"/>')));

    assert.deepEqual(
        foregrounds(result, ['Siyah', 'Beyaz', 'Açıkta beyaz', 'Açıkta siyah', 'Vurguda siyah']),
        ['-16777216', WHITE, WHITE, '-16777216', '-16777216']);
});

test('a footnote referenced from a dark cell is written in the notes section without the cell\'s white', async () => {
    const footnoteRef = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
    const mark = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>';
    const result = await convertBody(table([[[p(r('Başlık') + footnoteRef), NAVY]]]), {
        footnotes: { 1: p(mark + r(' ') + r('Not metni') + r(' vurgulu', '<w:highlight w:val="black"/>')) }
    });

    assert.deepEqual(foregrounds(result, ['Başlık', 'Not metni', ' vurgulu']), [WHITE, null, WHITE]);
});

test('isDarkColor is true below the luminance where white contrasts better than black', () => {
    const context = vm.createContext({});
    vm.runInContext(fs.readFileSync(path.resolve(__dirname, '..', 'js', 'utils.js'), 'utf8'), context,
        { filename: 'js/utils.js' });
    const { isDarkColor } = context;

    for (const dark of ['#000000', '#1F3864', '333333', '#000080', '#0000FF', '#757575']) {
        assert.equal(isDarkColor(dark), true, dark);
    }
    for (const light of ['#FFFFFF', '#D9D9D9', '#FFFF00', '#00FF00', '#00FFFF', '#999999', '#767676', '#808080', '#FF0000']) {
        assert.equal(isDarkColor(light), false, light);
    }
    // Missing or malformed colors are not dark
    for (const none of [null, undefined, '', 'auto', '#12345', 'GGGGGG']) {
        assert.equal(isDarkColor(none), false, String(none));
    }
});
