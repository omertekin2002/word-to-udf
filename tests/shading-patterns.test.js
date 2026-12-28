const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf } = require('./helpers');

// Word's percentage shading patterns (w:shd w:val="pct5" … "pct95", ST_Shd, ECMA-376 17.18.78) draw
// dots of the pattern color (w:color) over the fill (w:fill), which reads as the two colors mixed at
// the pattern's share: Word 97–2003's "Shading 10%" (pct10, auto on auto) is a 10% grey. They are
// written as that mix, each channel fill × (1 − share) + color × share, rounded, with an auto pattern
// color black and an auto or missing fill white, in run shading (background), cell, table style and
// conditional format shading (fillColor), and in the paragraph shading check (paragraphShading).
// The stripe and cross patterns mix at one third, the share LibreOffice's Writer import uses.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const shd = (val, color, fill) => `<w:shd w:val="${val}"${color === undefined ? '' : ` w:color="${color}"`}` +
    `${fill === undefined ? '' : ` w:fill="${fill}"`}/>`;
// A one-row table of cells, each [text, tcPr], with an optional w:tblPr
const table = (cells, tblPr = '') => '<w:tbl>' + (tblPr ? `<w:tblPr>${tblPr}</w:tblPr>` : '') +
    '<w:tblGrid>' + cells.map(() => '<w:gridCol w:w="2000"/>').join('') + '</w:tblGrid><w:tr>' +
    cells.map(([text, tcPr = '']) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${tcPr}</w:tcPr>${p(r(text))}</w:tc>`).join('') +
    '</w:tr></w:tbl>';
const NORMAL = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';

/** The Java-style signed ARGB integer the UDF writes for an opaque RGB hex color */
const argb = hex => String((0xFF000000 | parseInt(hex, 16)) | 0);

/** The one <content> holding this text */
function contentOf({ doc, content }, text) {
    const found = [...doc.querySelectorAll('content[startOffset]')].filter(el => textOf(el, content) === text);
    assert.equal(found.length, 1, `${JSON.stringify(text)} is held by ${found.length} content elements`);
    return found[0];
}

/** The background of each text's <content> (null when absent) */
const backgrounds = (result, texts) => texts.map(text => contentOf(result, text).getAttribute('background'));

/** The fillColor of each text's <cell> (null when absent) */
const fills = (result, texts) => texts.map(text => contentOf(result, text).closest('cell').getAttribute('fillColor'));

/** The example of each occurrence of one kind of finding */
const examples = (parsed, code) => {
    const found = JSON.parse(JSON.stringify(parsed.findings)).find(item => item.code === code);
    return found ? found.occurrences.map(occurrence => occurrence.example) : [];
};

test('the issue\'s reproduction: percentage and stripe patterns are written as the color Word shows', async () => {
    const result = await convertBody(
        table([['Gri hücre', shd('pct10', 'auto', 'auto')], ['Desen hücre', shd('pct25', '000000', 'FFFFFF')],
            ['Çizgili', shd('horzStripe', 'auto', 'auto')]]) +
        p(r('Gri yazı', shd('pct15', 'auto', 'auto')) + r('Turuncu', shd('pct50', 'FF0000', 'FFFF00'))) +
        p(r('Gri paragraf'), shd('pct10', 'auto', 'auto')));

    assert.deepEqual(fills(result, ['Gri hücre', 'Desen hücre', 'Çizgili']), [argb('E6E6E6'), argb('BFBFBF'), argb('AAAAAA')]);
    assert.deepEqual(backgrounds(result, ['Gri yazı', 'Turuncu']), [argb('D9D9D9'), argb('FF8000')]);
    assert.deepEqual(examples(result.parsed, 'paragraphBoxes'), ['Gri paragraf']);
    assert.equal(argb('E6E6E6'), '-1644826');
});

test('every percentage pattern mixes at its share, pct12, pct37, pct62 and pct87 at 12.5%, 37.5%, 62.5% and 87.5%', async () => {
    const shares = {
        pct5: 5, pct10: 10, pct12: 12.5, pct15: 15, pct20: 20, pct25: 25, pct30: 30, pct35: 35, pct37: 37.5,
        pct40: 40, pct45: 45, pct50: 50, pct55: 55, pct60: 60, pct62: 62.5, pct65: 65, pct70: 70, pct75: 75,
        pct80: 80, pct85: 85, pct87: 87.5, pct90: 90, pct95: 95
    };
    const grey = percent => Math.round(255 * (1 - percent / 100)).toString(16).toUpperCase().padStart(2, '0').repeat(3);
    const names = Object.keys(shares);
    const result = await convertBody(p(names.map(name => r(name, shd(name, 'auto', 'auto'))).join('')));

    assert.deepEqual(backgrounds(result, names), names.map(name => argb(grey(shares[name]))));
    // The half-percent family, spelled out: rounding 12% or 13% would give E0 or DE, not DF
    assert.deepEqual(['pct12', 'pct37', 'pct62', 'pct87'].map(name => grey(shares[name])),
        ['DFDFDF', '9F9F9F', '606060', '202020']);
});

test('the stripe and cross patterns mix at one third, in cells and runs', async () => {
    const patterns = ['horzStripe', 'vertStripe', 'reverseDiagStripe', 'diagStripe', 'horzCross', 'diagCross',
        'thinHorzStripe', 'thinVertStripe', 'thinReverseDiagStripe', 'thinDiagStripe', 'thinHorzCross', 'thinDiagCross'];
    const result = await convertBody(
        table(patterns.map(name => [`hücre ${name}`, shd(name, 'FF0000', 'FFFFFF')])) +
        p(patterns.map(name => r(`yazı ${name}`, shd(name, '000000', 'auto'))).join('')));

    // FF0000 over FFFFFF at 33.3%: 255 × 0.667 = 170 (AA) in green and blue
    assert.deepEqual(fills(result, patterns.map(name => `hücre ${name}`)), patterns.map(() => argb('FFAAAA')));
    assert.deepEqual(backgrounds(result, patterns.map(name => `yazı ${name}`)), patterns.map(() => argb('AAAAAA')));
});

test('auto handling: an auto or missing pattern color is black, an auto or missing fill white', async () => {
    const result = await convertBody(
        p(r('renksiz', shd('pct50', undefined, '0000FF')) + r('dolgusuz', shd('pct50', '0000FF')) +
          r('ikisi yok', shd('pct50')) + r('beyaz desen', shd('pct50', 'FFFFFF', 'auto'))) +
        table([['hücre renksiz', shd('pct50', 'auto', '0000FF')], ['hücre dolgusuz', shd('pct50', '0000FF', 'auto')]]));

    // 0000FF and 000000 at 50%: 00 00 80 (127.5 rounds up); FFFFFF and 0000FF at 50%: 80 80 FF
    assert.deepEqual(backgrounds(result, ['renksiz', 'dolgusuz', 'ikisi yok', 'beyaz desen']),
        [argb('000080'), argb('8080FF'), argb('808080'), argb('FFFFFF')]);
    assert.deepEqual(fills(result, ['hücre renksiz', 'hücre dolgusuz']), [argb('000080'), argb('8080FF')]);
});

test('clear, solid, nil, auto-fill clear and malformed colors: a solid pattern in the automatic color is black', async () => {
    const result = await convertBody(
        p(r('düz', shd('clear', 'auto', 'D9D9D9')) + r('dolu', shd('solid', 'FF0000', 'auto')) +
          r('dolu otomatik', shd('solid', 'auto', '00FF00')) + r('nil', shd('nil', undefined, 'D9D9D9')) +
          r('otomatik', shd('clear', 'auto', 'auto')) + r('bozuk', shd('clear', 'auto', 'D9D9')) +
          r('bozuk desen', shd('pct25', 'auto', 'D9D9')) + r('bozuk renk', shd('pct25', '12', 'FFFFFF'))) +
        table([['hücre düz', shd('clear', 'auto', 'D9D9D9')], ['hücre dolu', shd('solid', '0000FF', 'FFFFFF')],
            ['hücre otomatik', shd('clear', 'auto', 'auto')], ['hücre dolu otomatik', shd('solid', 'auto', 'auto')],
            ['hücre nil', shd('nil')]]));

    assert.deepEqual(backgrounds(result, ['düz', 'dolu', 'dolu otomatik', 'nil', 'otomatik', 'bozuk', 'bozuk desen', 'bozuk renk']),
        [argb('D9D9D9'), argb('FF0000'), argb('000000'), null, null, null, null, argb('FFFFFF')]);
    assert.deepEqual(fills(result, ['hücre düz', 'hücre dolu', 'hücre otomatik', 'hücre dolu otomatik', 'hücre nil']),
        [argb('D9D9D9'), argb('0000FF'), null, argb('000000'), null]);
});

test('a pattern-shaded paragraph is reported, through its style too; an auto clear one is not', async () => {
    const styles = NORMAL + '<w:style w:type="paragraph" w:styleId="Gri"><w:name w:val="Gri"/>' +
        `<w:pPr>${shd('pct20', 'auto', 'auto')}</w:pPr></w:style>`;
    const { parsed } = await convertBody(
        p(r('Yüzde on'), shd('pct10', 'auto', 'auto')) +
        p(r('Temiz'), shd('clear', 'auto', 'auto')) +
        p(r('Stilden'), '<w:pStyle w:val="Gri"/>') +
        p(r('Stil kapalı'), '<w:pStyle w:val="Gri"/>' + shd('clear', 'auto', 'auto')) +
        table([['Hücrede']]).replace('<w:p>', `<w:p><w:pPr>${shd('diagCross', 'auto', 'auto')}</w:pPr>`),
        { styles });

    // In the body it is written as a table; in a cell it can't be
    assert.deepEqual(examples(parsed, 'paragraphBoxes'), ['Yüzde on', 'Stilden']);
    assert.deepEqual(examples(parsed, 'paragraphShading'), ['Hücrede']);
});

test('a table style\'s whole-table shading and a conditional format\'s shading with a pattern are mixed', async () => {
    const styles = NORMAL +
        '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style>' +
        '<w:style w:type="table" w:styleId="Eski"><w:name w:val="Eski"/><w:basedOn w:val="TableNormal"/>' +
        `<w:tcPr>${shd('pct5', 'auto', 'auto')}</w:tcPr>` +
        `<w:tblStylePr w:type="firstRow"><w:tcPr>${shd('pct25', 'auto', 'auto')}</w:tcPr></w:tblStylePr>` +
        `<w:tblStylePr w:type="lastRow"><w:tcPr>${shd('pct50', 'FF0000', 'FFFF00')}</w:tcPr></w:tblStylePr></w:style>`;
    const look = '<w:tblStyle w:val="Eski"/><w:tblLook w:firstRow="1" w:lastRow="1" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/>';
    const row = (text, tcPr = '') => `<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${tcPr}</w:tcPr>${p(r(text))}</w:tc></w:tr>`;
    const result = await convertBody(
        `<w:tbl><w:tblPr>${look}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>` +
        row('Başlık') + row('Gövde') + row('Kendi', shd('clear', 'auto', 'auto')) + row('Toplam') + '</w:tbl>',
        { styles });

    // pct5 auto on auto: 255 × 0.95 = 242 (F2); pct25: BF; pct50 red on yellow: FF8000. The cell's own
    // clear auto shading still wins over the style's, writing no fillColor.
    assert.deepEqual(fills(result, ['Başlık', 'Gövde', 'Kendi', 'Toplam']),
        [argb('BFBFBF'), argb('F2F2F2'), null, argb('FF8000')]);
});
