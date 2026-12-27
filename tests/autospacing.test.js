const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

// HTML auto spacing (w:beforeAutospacing / w:afterAutospacing, ECMA-376 17.3.1.33). Text pasted
// from a web page gets Word's built-in Normal (Web) style, whose w:before/w:after of 100 twips
// (5 pt) are only a fallback: Word lays the paragraph out with its own automatic spacing, 14 pt,
// with one gap between two such paragraphs and none at the edges of a table cell. Between any two
// paragraphs Word leaves the larger of the two spaces; the UDF's add up, so the second is written
// with what it has over the first (see tests/collapsed-spacing.test.js).

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const pStyle = id => `<w:pStyle w:val="${id}"/>`;
const styled = (id, text, pPr = '') => p(r(text), pStyle(id) + pPr);
const AUTO = '<w:spacing w:before="100" w:beforeAutospacing="1" w:after="100" w:afterAutospacing="1"/>';
const web = (text, pPr = '') => styled('NormalWeb', text, pPr);

const style = (id, pPr, { basedOn = 'Normal', isDefault = false } = {}) =>
    `<w:style w:type="paragraph"${isDefault ? ' w:default="1"' : ''} w:styleId="${id}"><w:name w:val="${id}"/>` +
    (basedOn ? `<w:basedOn w:val="${basedOn}"/>` : '') + `<w:pPr>${pPr}</w:pPr></w:style>`;
// Word's default template: Normal has 8 pt after; Normal (Web) is based on it, as Word defines it
const NORMAL = style('Normal', '<w:spacing w:after="160"/>', { basedOn: null, isDefault: true });
const NORMAL_WEB = style('NormalWeb', AUTO);
const STYLES = NORMAL + NORMAL_WEB;
const DO_NOT_USE_HTML = '<w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat>';

const tbl = (rows, tblPr = '') => `<w:tbl>${tblPr ? `<w:tblPr>${tblPr}</w:tblPr>` : ''}` +
    '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
    rows.map(cells => `<w:tr>${cells.map(cell => `<w:tc>${cell}</w:tc>`).join('')}</w:tr>`).join('') + '</w:tbl>';
// A floating text box the way Word writes it, DrawingML with a VML fallback
const textBox = inner => '<w:r><mc:AlternateContent>' +
    '<mc:Choice Requires="wps"><w:drawing><wp:anchor><wp:extent cx="914400" cy="914400"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    `<wps:wsp><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp>` +
    '</a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>' +
    `<mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback>` +
    '</mc:AlternateContent></w:r>';
const header = inner => ({ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner });
const NUMBERING = '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
    '<w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
const NUMBERED = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
// A second list on the same list definition, which Word numbers separately
const TWO_LISTS = NUMBERING + '<w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num>';
const numberedIn = numId => `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr>`;

/** [SpaceAbove, SpaceBelow] of the one UDF paragraph holding this text */
function spacingOf(doc, content, text) {
    const found = [...doc.querySelectorAll('content[startOffset]')]
        .filter(el => textOf(el, content) === text)
        .map(el => el.closest('paragraph'));
    assert.equal(found.length, 1, `${JSON.stringify(text)} is held by ${found.length} paragraphs`);
    return [found[0].getAttribute('SpaceAbove'), found[0].getAttribute('SpaceBelow')];
}

/** [SpaceAbove, SpaceBelow] of each text's paragraph */
const spacings = (result, texts) => texts.map(text => spacingOf(result.doc, result.content, text));

test('Normal (Web) paragraphs get 14 pt auto spacing, with one 14 pt gap between two of them', async () => {
    const texts = ['Dilekçe', 'Madde bir', 'Madde iki', 'Sonuç'];
    const result = await convertBody(p(r('Dilekçe')) + web('Madde bir') + web('Madde iki') + p(r('Sonuç')),
        { styles: STYLES });

    assert.deepEqual(spacings(result, texts), [
        [null, '8.0'],
        // The larger space counts: 14 pt, of which the paragraph before it has 8
        ['6.0', '14.0'],
        // The space after the paragraph before it is the one gap between them
        [null, '14.0'],
        [null, '8.0']
    ]);
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('auto spacing set on the paragraph itself, or through a w:basedOn chain, works the same', async () => {
    const styles = STYLES + style('Karar', '<w:ind w:left="720"/>', { basedOn: 'NormalWeb' });
    const result = await convertBody(
        p(r('Giriş')) + p(r('Doğrudan bir'), AUTO) + p(r('Doğrudan iki'), AUTO) + p(r('Ara')) + styled('Karar', 'Zincir'),
        { styles });

    assert.deepEqual(spacings(result, ['Doğrudan bir', 'Doğrudan iki', 'Ara', 'Zincir']), [
        ['6.0', '14.0'],
        [null, '14.0'],
        [null, '8.0'],
        ['6.0', '14.0']
    ]);
});

test('the document\'s first paragraph has no auto space before', async () => {
    const result = await convertBody(web('İlk') + web('İkinci'), { styles: STYLES });

    assert.deepEqual(spacings(result, ['İlk', 'İkinci']), [[null, '14.0'], [null, '14.0']]);
});

test('a body table separates auto-spaced paragraphs, so both keep their space', async () => {
    const result = await convertBody(p(r('Başlık')) + web('Önce') + tbl([[p(r('Hücre'))]]) + web('Sonra'), { styles: STYLES });

    assert.deepEqual(spacings(result, ['Önce', 'Sonra']), [['6.0', '14.0'], ['14.0', '14.0']]);
});

test('in a table cell, the first paragraph has no auto space before and the last none after', async () => {
    const result = await convertBody(p(r('Başlık')) + tbl([
        [web('Hücre bir') + web('Hücre iki') + web('Hücre üç'), web('Tek')],
        [web('Üst') + tbl([[web('İç')]]) + web('Alt'), p(r('Düz'))]
    ]), { styles: STYLES });

    assert.deepEqual(spacings(result, ['Hücre bir', 'Hücre iki', 'Hücre üç', 'Tek', 'Üst', 'İç', 'Alt', 'Düz']), [
        [null, '14.0'],
        [null, '14.0'],
        [null, null],
        [null, null],
        // A nested table separates the paragraphs around it; its own cell has edges of its own
        [null, '14.0'],
        [null, null],
        ['14.0', null],
        [null, '8.0']
    ]);
});

test('a numbered last paragraph in a cell keeps its auto space after, with no gap between the items', async () => {
    const result = await convertBody(p(r('Başlık')) + tbl([[web('Bir', NUMBERED) + web('İki', NUMBERED) + web('Üç', NUMBERED)]]),
        { styles: STYLES, numbering: NUMBERING });

    // The way LibreOffice's testTdf133363 pins it: no auto space between items of the same list
    assert.deepEqual(spacings(result, ['Bir', 'İki', 'Üç']), [[null, null], [null, null], [null, '14.0']]);
});

test('items of the same numbered list have no auto space between them, and the list keeps it above and below', async () => {
    const texts = ['Dilekçe', 'Bir', 'İki', 'Üç', 'Sonuç'];
    const result = await convertBody(p(r('Dilekçe')) + web('Bir', NUMBERED) + web('İki', NUMBERED) + web('Üç', NUMBERED) +
        p(r('Sonuç')), { styles: STYLES, numbering: NUMBERING });

    assert.deepEqual(spacings(result, texts), [
        [null, '8.0'],
        ['6.0', null],
        [null, null],
        [null, '14.0'],
        [null, '8.0']
    ]);
    assert.deepEqual(findingSummaries(result.parsed.findings), []);
});

test('numbering through the paragraph style puts the items in one list, as direct w:numPr does', async () => {
    const styles = STYLES + style('Madde', NUMBERED, { basedOn: 'NormalWeb' });
    const result = await convertBody(p(r('Dilekçe')) + styled('Madde', 'Bir') + styled('Madde', 'İki') +
        styled('Madde', 'Üç') + p(r('Sonuç')), { styles, numbering: NUMBERING });

    assert.deepEqual(spacings(result, ['Bir', 'İki', 'Üç']), [['6.0', null], [null, null], [null, '14.0']]);
});

test('directly numbered paragraphs of different lists keep one auto space between them', async () => {
    const result = await convertBody(p(r('Giriş')) + web('Bir', numberedIn(1)) + web('Başka', numberedIn(2)) +
        web('Yine', numberedIn(2)), { styles: STYLES, numbering: TWO_LISTS });

    // A w:numId of its own starts a new list, so the auto spaces between the two lists only
    // collapse into one gap; inside the second list there is none
    assert.deepEqual(spacings(result, ['Bir', 'Başka', 'Yine']), [['6.0', '14.0'], [null, null], [null, '14.0']]);
});

test('a paragraph numbered through its style is in the same list as any numbered paragraph before it', async () => {
    const styles = STYLES + style('Madde', numberedIn(2), { basedOn: 'NormalWeb' });
    const result = await convertBody(p(r('Giriş')) + web('Doğrudan', numberedIn(1)) + styled('Madde', 'Stilden') +
        web('Yeniden', numberedIn(1)), { styles, numbering: TWO_LISTS });

    // LibreOffice drops the auto space "even for mixed list styles" when the second paragraph's
    // numbering comes from its style; a direct w:numId must match the paragraph before it
    assert.deepEqual(spacings(result, ['Doğrudan', 'Stilden', 'Yeniden']), [['6.0', null], [null, '14.0'], [null, '14.0']]);
});

test('an explicit space on a list item stays next to another item of the same list', async () => {
    const result = await convertBody(p(r('Giriş')) + web('Bir', NUMBERED + '<w:spacing w:after="60"/>') +
        web('İki', NUMBERED + '<w:spacing w:before="120"/>') + web('Üç', NUMBERED) + p(r('Son')),
        { styles: STYLES, numbering: NUMBERING });

    assert.deepEqual(spacings(result, ['Bir', 'İki', 'Üç']), [
        // Its own w:after has no auto flag; the next item's auto space before is dropped
        ['6.0', '3.0'],
        // Its own w:before stays, 6 pt with the 3 above it; its auto space after is dropped
        ['3.0', null],
        [null, '14.0']
    ]);
});

test('a list item next to an unnumbered auto-spaced paragraph keeps its auto spaces on that side', async () => {
    const result = await convertBody(p(r('Giriş')) + web('Önce') + web('Bir', NUMBERED) + web('İki', NUMBERED) + web('Sonra'),
        { styles: STYLES, numbering: NUMBERING });

    assert.deepEqual(spacings(result, ['Önce', 'Bir', 'İki', 'Sonra']), [
        ['6.0', '14.0'],
        [null, null],
        [null, '14.0'],
        [null, '14.0']
    ]);
});

test('a table style\'s w:pPr can set auto spacing in its cells', async () => {
    const tableStyle = '<w:style w:type="table" w:styleId="Izgara"><w:name w:val="Izgara"/><w:pPr>' +
        '<w:spacing w:before="100" w:beforeAutospacing="1" w:after="100" w:afterAutospacing="1"/></w:pPr></w:style>';
    const result = await convertBody(p(r('Başlık')) +
        tbl([[p(r('Bir')) + p(r('İki')) + p(r('Üç'), '<w:spacing w:after="120"/>')]], '<w:tblStyle w:val="Izgara"/>'),
        { styles: NORMAL + tableStyle });

    // Normal's own w:after="160" wins over the table style's (see Paragraph spacing), so only the
    // space before is auto: 14 pt between the paragraphs, the larger of the two
    assert.deepEqual(spacings(result, ['Bir', 'İki', 'Üç']), [[null, '8.0'], ['6.0', '8.0'], ['6.0', '6.0']]);
});

test('an explicit w:before or w:after without the flag, or the flag off, turns inherited auto spacing off', async () => {
    const result = await convertBody(p(r('Giriş')) +
        web('Kapalı', '<w:spacing w:before="240" w:beforeAutospacing="0"/>') +
        web('Açık sayı', '<w:spacing w:after="60"/>') +
        web('Bayraksız', '<w:spacing w:beforeAutospacing="off"/>') +
        p(r('Düz'), '<w:spacing w:before="100" w:after="100"/>'),
        { styles: STYLES });

    assert.deepEqual(spacings(result, ['Kapalı', 'Açık sayı', 'Bayraksız', 'Düz']), [
        // 12 pt from the paragraph above, which has 8 of them
        ['4.0', '14.0'],
        // Its own w:after replaces the inherited auto space after; the paragraph before it has auto
        // space after, so its own auto space before is dropped
        [null, '3.0'],
        // Auto off with no w:before of its own falls back to the style's 100 twips
        ['2.0', '14.0'],
        [null, '5.0']
    ]);
});

test('document defaults can set auto spacing, and a style\'s explicit w:before turns it off', async () => {
    const styles = `<w:docDefaults><w:pPrDefault><w:pPr>${AUTO}</w:pPr></w:pPrDefault></w:docDefaults>` +
        style('Normal', '', { basedOn: null, isDefault: true }) + style('Baslik', '<w:spacing w:before="240"/>');
    const result = await convertBody(p(r('Bir')) + p(r('İki')) + styled('Baslik', 'Başlık'), { styles });

    assert.deepEqual(spacings(result, ['Bir', 'İki', 'Başlık']), [[null, '14.0'], [null, '14.0'], [null, '14.0']]);
});

test('contextual spacing still drops the space between same-style paragraphs after auto spacing', async () => {
    const styles = NORMAL + style('NormalWeb', AUTO + '<w:contextualSpacing/>');
    const result = await convertBody(p(r('Giriş')) + web('Bir') + web('İki') + p(r('Son')), { styles });

    assert.deepEqual(spacings(result, ['Bir', 'İki', 'Son']), [['6.0', null], [null, '14.0'], [null, '8.0']]);
});

test('when contextual spacing drops only the first paragraph\'s auto space after, the second keeps its space before', async () => {
    const styles = NORMAL + style('NormalWeb', AUTO + '<w:contextualSpacing/>');
    const result = await convertBody(p(r('Giriş')) + web('Bir') + web('İki', '<w:contextualSpacing w:val="0"/>') + p(r('Son')),
        { styles });

    assert.deepEqual(spacings(result, ['Bir', 'İki']), [['6.0', null], ['14.0', '14.0']]);
});

test('a text box\'s first paragraph has no auto space before', async () => {
    const result = await convertBody(p(r('Giriş')) + p(r('Çapa') + textBox(web('Kutu bir') + web('Kutu iki'))), { styles: STYLES });

    assert.deepEqual(spacings(result, ['Kutu bir', 'Kutu iki']), [[null, '14.0'], [null, '14.0']]);
});

test('in the converted header, auto spaces between paragraphs don\'t add up', async () => {
    const result = await convertBody(p(r('Gövde')), {
        styles: STYLES,
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [header(web('Üst bir') + web('Üst iki'))]
    });

    assert.deepEqual(spacings(result, ['Üst bir', 'Üst iki']), [['14.0', '14.0'], [null, '14.0']]);
});

test('with w:doNotUseHTMLParagraphAutoSpacing, auto spacing is a fixed 5 pt before and 10 pt after (ECMA-376)', async () => {
    const result = await convertBody(web('İlk') + web('İkinci') + tbl([[web('Hücre bir') + web('Hücre iki')]]),
        { styles: STYLES, settings: DO_NOT_USE_HTML });

    // Nothing is collapsed or dropped at the document's or a cell's edges
    assert.deepEqual(spacings(result, ['İlk', 'İkinci', 'Hücre bir', 'Hücre iki']), [
        ['5.0', '10.0'],
        ['5.0', '10.0'],
        ['5.0', '10.0'],
        ['5.0', '10.0']
    ]);
});

test('with w:doNotUseHTMLParagraphAutoSpacing, items of one list keep their fixed auto spaces', async () => {
    const result = await convertBody(web('Bir', NUMBERED) + web('İki', NUMBERED),
        { styles: STYLES, numbering: NUMBERING, settings: DO_NOT_USE_HTML });

    assert.deepEqual(spacings(result, ['Bir', 'İki']), [['5.0', '10.0'], ['5.0', '10.0']]);
});

test('w:doNotUseHTMLParagraphAutoSpacing turned off keeps the HTML rules', async () => {
    const result = await convertBody(web('İlk') + web('İkinci'), {
        styles: STYLES, settings: '<w:compat><w:doNotUseHTMLParagraphAutoSpacing w:val="0"/></w:compat>'
    });

    assert.deepEqual(spacings(result, ['İlk', 'İkinci']), [[null, '14.0'], [null, '14.0']]);
});
