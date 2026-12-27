const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

// A table style's whole-table run properties (its direct w:rPr, ECMA-376 17.7.6) apply to the runs
// in its cells, between the document defaults and the paragraph style chain (17.7.2), and its
// whole-table cell shading (w:tcPr/w:shd) to every cell, under the cell's own w:shd.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const pStyle = id => `<w:pStyle w:val="${id}"/>`;

const NORMAL = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
const tableStyle = (id, { rPr = '', tcPr = '', basedOn = null, isDefault = false, extra = '' } = {}) =>
    `<w:style w:type="table"${isDefault ? ' w:default="1"' : ''} w:styleId="${id}"><w:name w:val="${id}"/>` +
    (basedOn ? `<w:basedOn w:val="${basedOn}"/>` : '') + (rPr ? `<w:rPr>${rPr}</w:rPr>` : '') +
    (tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : '') + extra + '</w:style>';
const paragraphStyle = (id, rPr, { basedOn = 'Normal', isDefault = false } = {}) =>
    `<w:style w:type="paragraph"${isDefault ? ' w:default="1"' : ''} w:styleId="${id}"><w:name w:val="${id}"/>` +
    (basedOn ? `<w:basedOn w:val="${basedOn}"/>` : '') + `<w:rPr>${rPr}</w:rPr></w:style>`;
const characterStyle = (id, rPr) =>
    `<w:style w:type="character" w:styleId="${id}"><w:name w:val="${id}"/><w:rPr>${rPr}</w:rPr></w:style>`;
const NORMAL_TABLE = tableStyle('TableNormal', { isDefault: true });
const shd = fill => `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;

// The issue's reproduction: Arial, bold, 1F3864, 10 pt, every cell shaded EEEEEE
const KUCUK_RPR = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:color w:val="1F3864"/><w:sz w:val="20"/>';
const KUCUK = tableStyle('Kucuk', { rPr: KUCUK_RPR, tcPr: shd('EEEEEE'), basedOn: 'TableNormal' });
const STYLES = NORMAL + NORMAL_TABLE + KUCUK;

const tbl = (rows, styleId = 'Kucuk') =>
    `<w:tbl><w:tblPr>${styleId ? `<w:tblStyle w:val="${styleId}"/>` : ''}</w:tblPr>` +
    '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
    rows.map(cells => `<w:tr>${cells.map(cell => `<w:tc>${cell}</w:tc>`).join('')}</w:tr>`).join('') + '</w:tbl>';

// Java-style signed ARGB integer of a hex color, as the generator writes it
const argb = hex => String((0xFF000000 | parseInt(hex, 16)) | 0);

/** The one <content> holding this text */
function contentOf({ doc, content }, text) {
    const found = [...doc.querySelectorAll('content[startOffset]')].filter(el => textOf(el, content) === text);
    assert.equal(found.length, 1, `${JSON.stringify(text)} is held by ${found.length} content elements`);
    return found[0];
}

const RUN_NAMES = ['family', 'size', 'bold', 'italic', 'underline', 'foreground'];

/** The listed attributes of each text's <content> (null when absent) */
function runs(result, texts, names = RUN_NAMES) {
    return texts.map(text => names.map(name => contentOf(result, text).getAttribute(name)));
}

/** The fillColor of each text's <cell> (null when absent) */
function fills(result, texts) {
    return texts.map(text => contentOf(result, text).closest('cell').getAttribute('fillColor'));
}

const BODY = ['Times New Roman', '10', null, null, null, null];
const STYLED = ['Arial', '10', 'true', null, null, argb('1F3864')];

test('a table style\'s font, size, bold and color apply to its cells, and its shading to every cell; body text is unchanged', async () => {
    const result = await convertBody(p(r('Önce')) + tbl([[p(r('Alacaklı')), p(r('Tutar'))], [p(r('Ali')), p(r('1.000 TL'))]]) + p(r('Sonra')),
        { styles: STYLES });

    assert.deepEqual(runs(result, ['Önce', 'Sonra']), [BODY, BODY]);
    assert.deepEqual(runs(result, ['Alacaklı', 'Tutar', 'Ali', '1.000 TL']), [STYLED, STYLED, STYLED, STYLED]);
    assert.deepEqual(fills(result, ['Alacaklı', 'Tutar', 'Ali', '1.000 TL']), Array(4).fill(argb('EEEEEE')));
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('a table style\'s italic and underline apply to its cells', async () => {
    const styles = NORMAL + NORMAL_TABLE + tableStyle('Egik', { rPr: '<w:i/><w:u w:val="single"/>' });
    const result = await convertBody(tbl([[p(r('Eğik')), p(r('Eğik2'))]], 'Egik'), { styles });

    assert.deepEqual(runs(result, ['Eğik'], ['italic', 'underline', 'bold']), [['true', 'true', null]]);
});

test('a table style based on another inherits its run properties and shading; a child\'s own value wins', async () => {
    const inherits = tableStyle('Inherits', { basedOn: 'Kucuk' });
    const own = tableStyle('Own', { rPr: '<w:sz w:val="28"/><w:color w:val="auto"/>', tcPr: shd('D9D9D9'), basedOn: 'Kucuk' });
    const cleared = tableStyle('Cleared', { tcPr: shd('auto'), basedOn: 'Kucuk' });
    const result = await convertBody(
        tbl([[p(r('Miras')), p(r('Miras2'))]], 'Inherits') + tbl([[p(r('Kendi')), p(r('Kendi2'))]], 'Own') +
        tbl([[p(r('Temiz')), p(r('Temiz2'))]], 'Cleared'),
        { styles: STYLES + inherits + own + cleared });

    assert.deepEqual(runs(result, ['Miras', 'Kendi', 'Temiz']), [
        STYLED,
        // The size from the child, the color turned back to automatic; the font and bold from Kucuk
        ['Arial', '14', 'true', null, null, null],
        STYLED
    ]);
    // An "auto" fill on the child clears the parent's shading
    assert.deepEqual(fills(result, ['Miras', 'Kendi', 'Temiz']), [argb('EEEEEE'), argb('D9D9D9'), null]);
});

test('a table without w:tblStyle, or naming a missing style, takes the default table style\'s run properties and shading', async () => {
    const styles = NORMAL + tableStyle('Plain', { rPr: KUCUK_RPR, tcPr: shd('EEEEEE'), isDefault: true });
    const result = await convertBody(p(r('Önce')) + tbl([[p(r('Yok')), p(r('Yok2'))]], null) +
        tbl([[p(r('Eksik')), p(r('Eksik2'))]], 'Missing'), { styles });

    assert.deepEqual(runs(result, ['Önce', 'Yok', 'Eksik']), [BODY, STYLED, STYLED]);
    assert.deepEqual(fills(result, ['Yok', 'Eksik']), [argb('EEEEEE'), argb('EEEEEE')]);
});

test('a paragraph style\'s and a character style\'s run properties win over the table style\'s; a run\'s own w:rPr over all', async () => {
    const styles = STYLES +
        paragraphStyle('Buyuk', '<w:rFonts w:ascii="Georgia"/><w:sz w:val="28"/>') +
        characterStyle('Kirmizi', '<w:color w:val="C00000"/><w:sz w:val="16"/>');
    const result = await convertBody(tbl([
        [p(r('Paragraf stili'), pStyle('Buyuk')), p(r('Karakter stili', '<w:rStyle w:val="Kirmizi"/>'))],
        [p(r('Doğrudan', '<w:rFonts w:ascii="Verdana"/><w:sz w:val="18"/><w:color w:val="00B050"/>'), pStyle('Buyuk')),
            p(r('Kapalı', '<w:b w:val="0"/>'))]
    ]), { styles });

    assert.deepEqual(runs(result, ['Paragraf stili', 'Karakter stili', 'Doğrudan', 'Kapalı']), [
        ['Georgia', '14', 'true', null, null, argb('1F3864')],
        ['Arial', '8', 'true', null, null, argb('C00000')],
        ['Verdana', '9', 'true', null, null, argb('00B050')],
        ['Arial', '10', null, null, null, argb('1F3864')]
    ]);
});

test('the default paragraph style (Normal) that sets a run property wins over the table style, as for paragraph properties', async () => {
    const styles = paragraphStyle('Normal', '<w:rFonts w:ascii="Calibri"/><w:sz w:val="22"/>', { basedOn: null, isDefault: true }) +
        NORMAL_TABLE + KUCUK;
    const result = await convertBody(tbl([[p(r('Normal hücre')), p(r('Normal hücre2'))]]), { styles });

    assert.deepEqual(runs(result, ['Normal hücre']), [['Calibri', '11', 'true', null, null, argb('1F3864')]]);
});

test('bold and italic toggle across the table, paragraph and character styles (ECMA-376 17.7.3)', async () => {
    // 17.7.3: in a style, turning a toggle property on flips the value the levels before it give,
    // and turning it off leaves it unchanged; direct formatting sets it outright. Bold is on in
    // Kucuk, so a paragraph style that also turns it on gives off, and a character style a third
    // time gives on again.
    const styles = STYLES +
        paragraphStyle('Kalin', '<w:b/><w:i/>') +
        paragraphStyle('KalinDegil', '<w:b w:val="0"/>') +
        characterStyle('KalinK', '<w:b/>');
    const result = await convertBody(tbl([
        [p(r('İki kez'), pStyle('Kalin')), p(r('Üç kez', '<w:rStyle w:val="KalinK"/>'), pStyle('Kalin'))],
        [p(r('Kapalı stil'), pStyle('KalinDegil')), p(r('Doğrudan açık', '<w:b/>'), pStyle('Kalin'))]
    ]), { styles });

    assert.deepEqual(runs(result, ['İki kez', 'Üç kez', 'Kapalı stil', 'Doğrudan açık'], ['bold', 'italic']), [
        [null, 'true'],
        ['true', 'true'],
        ['true', null],
        ['true', 'true']
    ]);

    // The same paragraph style outside the table: bold, as before
    const body = await convertBody(p(r('Gövde'), pStyle('Kalin')), { styles });
    assert.deepEqual(runs(body, ['Gövde'], ['bold', 'italic']), [['true', 'true']]);
});

test('a cell\'s own shading wins over the table style\'s; its "auto" fill writes none', async () => {
    const result = await convertBody(tbl([[
        '<w:tcPr>' + shd('FFC000') + '</w:tcPr>' + p(r('Turuncu')),
        '<w:tcPr>' + shd('auto') + '</w:tcPr>' + p(r('Boş'))
    ], [p(r('Stil')), '<w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>' + p(r('Stil2'))]]), { styles: STYLES });

    assert.deepEqual(fills(result, ['Turuncu', 'Boş', 'Stil', 'Stil2']), [argb('FFC000'), null, argb('EEEEEE'), argb('EEEEEE')]);
});

test('a nested table\'s cells take its own style; the outer cell\'s later paragraphs get the outer style again', async () => {
    const styles = STYLES + tableStyle('Inner', { rPr: '<w:rFonts w:ascii="Courier New"/><w:i/>', tcPr: shd('FFFF00') });
    const inner = tbl([[p(r('İç')), p(r('İç2'))]], 'Inner');
    const result = await convertBody(
        tbl([[p(r('Dış önce')) + inner + p(r('Dış sonra')), p(r('Yan'))]]) + p(r('Gövde')),
        { styles });

    assert.deepEqual(runs(result, ['Dış önce', 'İç', 'Dış sonra', 'Yan', 'Gövde']), [
        STYLED,
        ['Courier New', '10', null, 'true', null, null],
        STYLED,
        STYLED,
        BODY
    ]);
    assert.deepEqual(fills(result, ['Dış önce', 'İç', 'İç2', 'Yan']), [argb('EEEEEE'), argb('FFFF00'), argb('FFFF00'), argb('EEEEEE')]);
});

test('a text box anchored in a cell is a story of its own: the table style\'s run properties don\'t reach it', async () => {
    const textBox = inner => '<w:r><w:pict><v:shape><v:textbox><w:txbxContent>' + inner +
        '</w:txbxContent></v:textbox></v:shape></w:pict></w:r>';
    const result = await convertBody(
        tbl([[p(r('Hücre') + textBox(p(r('Kutu')))) + p(r('Hücre sonra')), p(r('Yan'))]]),
        { styles: STYLES });

    assert.deepEqual(runs(result, ['Hücre', 'Kutu', 'Hücre sonra']), [STYLED, BODY, STYLED]);
});

test('a firstRow format (w:tblStylePr) layers over the whole-table run properties in the header row only', async () => {
    const styles = NORMAL + NORMAL_TABLE + tableStyle('Banded', {
        rPr: '<w:rFonts w:ascii="Arial"/>',
        extra: '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr>' +
            `<w:tcPr>${shd('4472C4')}</w:tcPr></w:tblStylePr>`
    });
    const result = await convertBody(tbl([[p(r('Başlık')), p(r('Başlık2'))], [p(r('Satır')), p(r('Satır2'))]], 'Banded'),
        { styles });

    assert.deepEqual(runs(result, ['Başlık', 'Satır']), [
        ['Arial', '10', 'true', null, null, argb('FFFFFF')],
        ['Arial', '10', null, null, null, null]
    ]);
    assert.deepEqual(fills(result, ['Başlık', 'Satır']), [argb('4472C4'), null]);
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('a table style\'s hidden text is left out of its cells and reported, and a style level can show it again', async () => {
    const styles = NORMAL + NORMAL_TABLE + tableStyle('Gizli', { rPr: '<w:vanish/>' }) +
        paragraphStyle('Goster', '<w:vanish/>');
    const result = await convertBody(p(r('Görünür')) + tbl([[p(r('Gizli metin')), p(r('Açık metin'), pStyle('Goster'))]], 'Gizli'),
        { styles });

    assert.ok(!result.content.includes('Gizli metin'));
    assert.ok(result.content.includes('Açık metin'));
    assert.deepEqual(findingSummaries(result.parsed.findings).map(({ code }) => code), ['hiddenText']);
});

test('a footnote\'s table takes its table style\'s run properties; the note\'s other paragraphs don\'t', async () => {
    const footnoteRef = '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
    const note = p(r('Not metni')) + tbl([[p(r('Not hücresi')), p(r('Not hücresi2'))]]) +
        tbl([[p(r('Büyük hücre')), p(r('Büyük hücre2'))]], 'Buyuk') + p(r('Not sonu'));
    const styles = STYLES + tableStyle('Buyuk', { rPr: '<w:sz w:val="32"/>' }) + paragraphStyle('NotStili', '<w:sz w:val="18"/>');
    const result = await convertBody(p(r('Metin') + footnoteRef) + p(r('Gövde')), { styles, footnotes: { 1: note } });
    const names = ['family', 'size', 'bold', 'foreground'];

    assert.deepEqual(runs(result, ['Not metni', 'Not hücresi', 'Büyük hücre', 'Not sonu', 'Gövde'], names), [
        // Nothing sizes these runs: the note's 10 pt fallback
        ['Times New Roman', '10', null, null],
        ['Arial', '10', 'true', argb('1F3864')],
        // The table style's size wins over the fallback
        ['Times New Roman', '16', null, null],
        ['Times New Roman', '10', null, null],
        ['Times New Roman', '10', null, null]
    ]);

    // A paragraph style's size still wins over the table style's
    const styled = await convertBody(p(r('Metin') + footnoteRef), {
        styles, footnotes: { 1: tbl([[p(r('Stilli hücre'), pStyle('NotStili')), p(r('Yan'))]], 'Buyuk') }
    });
    assert.deepEqual(runs(styled, ['Stilli hücre', 'Yan'], ['size']), [['9'], ['16']]);
});

test('without a styles part, cells keep no table run layer or shading', async () => {
    const result = await convertBody(tbl([[p(r('Hücre')), p(r('Hücre2'))]]));
    // Text nothing sizes is 12 pt there, not the 10 pt of a document with styles
    assert.deepEqual(runs(result, ['Hücre']), [['Times New Roman', '12', null, null, null, null]]);
    assert.deepEqual(fills(result, ['Hücre']), [null]);
});
