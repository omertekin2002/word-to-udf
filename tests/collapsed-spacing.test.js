const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf } = require('./helpers');

// Between two paragraphs Word leaves the larger of the first's space after and the second's space
// before, as HTML does with margins, unless the document has the compatibility option Don't use HTML
// paragraph auto spacing. The UDF's SpaceBelow and SpaceAbove add up, so the second paragraph is
// written with what its space has over the first's.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const PAGE_BREAK = '<w:r><w:br w:type="page"/></w:r>';
/** A paragraph with this space before and after, in twips */
const spaced = (text, before, after, more = '') => p(r(text), `${more}<w:spacing w:before="${before}" w:after="${after}"/>`);
const tbl = inner => '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
    `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl>`;
const textBox = inner => '<w:r><w:pict><v:shape style="width:200pt;height:50pt"><v:textbox><w:txbxContent>' +
    `${inner}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;

/** SpaceAbove and SpaceBelow of the paragraph holding each text, in points */
const spaces = ({ doc, content }, texts) => texts.map(text => {
    const el = [...doc.querySelectorAll('elements content[startOffset]')].find(item => textOf(item, content).includes(text));
    const para = el.closest('paragraph');
    return [Number(para.getAttribute('SpaceAbove') || 0), Number(para.getAttribute('SpaceBelow') || 0)];
});

test('two paragraphs are as far apart as the larger of the space after the first and before the second', async () => {
    const result = await convertBody(
        spaced('Bir', 240, 240) + spaced('İki', 240, 240) + spaced('Üç', 120, 360) + spaced('Dört', 490, 0) + spaced('Beş', 200, 0));

    // 12, 12, 24.5 and 10 pt between them
    assert.deepEqual(spaces(result, ['Bir', 'İki', 'Üç', 'Dört', 'Beş']), [[12, 12], [0, 12], [0, 18], [6.5, 0], [10, 0]]);
});

test('with w:doNotUseHTMLParagraphAutoSpacing both spaces count', async () => {
    const result = await convertBody(spaced('Bir', 240, 240) + spaced('İki', 240, 240),
        { settings: '<w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat>' });

    assert.deepEqual(spaces(result, ['Bir', 'İki']), [[12, 12], [12, 12]]);
});

test('it holds in a table cell, a text box, the header and a footnote', async () => {
    const pair = name => spaced(`${name} bir`, 240, 240) + spaced(`${name} iki`, 360, 240);
    const result = await convertBody(
        tbl(pair('Hücre')) + p(r('Çapa') + textBox(pair('Kutu'))) + p(r('Not') + '<w:r><w:footnoteReference w:id="1"/></w:r>'), {
            sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
            parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: pair('Üst') }],
            footnotes: { 1: pair('Dipnot') }
        });

    for (const name of ['Hücre', 'Kutu', 'Üst', 'Dipnot']) {
        assert.deepEqual(spaces(result, [`${name} bir`, `${name} iki`]), [[12, 12], [6, 12]], name);
    }
});

test('a content control around either paragraph changes nothing, in a footnote as in the body', async () => {
    const control = inner => `<w:sdt><w:sdtPr/><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
    const pairs = name => [spaced(`${name} bir`, 120, 120), spaced(`${name} iki`, 160, 120)];
    for (const wrap of [([one, two]) => control(one) + control(two), ([one, two]) => control(one) + two, ([one, two]) => one + control(two), ([one, two]) => control(one + two)]) {
        const result = await convertBody(wrap(pairs('Gövde')) + p('<w:r><w:footnoteReference w:id="1"/></w:r>'), { footnotes: { 1: wrap(pairs('Dipnot')) } });
        for (const name of ['Gövde', 'Dipnot']) assert.deepEqual(spaces(result, [`${name} bir`, `${name} iki`]), [[6, 6], [2, 6]], `${name}: ${wrap}`);
    }
    // A table between two controls still parts them
    const parted = await convertBody(p('<w:r><w:footnoteReference w:id="1"/></w:r>'), {
        footnotes: { 1: control(spaced('Dipnot bir', 120, 120)) + tbl(p(r('Hücre'))) + control(spaced('Dipnot iki', 160, 120)) }
    });
    assert.deepEqual(spaces(parted, ['Dipnot iki']), [[8, 6]]);
});

test('a table, a text box\'s text or a page break between two paragraphs keeps both spaces', async () => {
    const result = await convertBody(
        spaced('Önce', 0, 240) + tbl(p(r('Hücre'))) + spaced('Tablodan sonra', 240, 240) +
        spaced('Yeni sayfada', 240, 240, '<w:pageBreakBefore/>') +
        p(r('Sayfa sonu') + PAGE_BREAK, '<w:spacing w:after="240"/>') + spaced('Kesmeden sonra', 240, 240) +
        p(r('Çapa') + textBox(p(r('Kutu'))), '<w:spacing w:after="240"/>') + spaced('Kutudan sonra', 240, 0));

    assert.deepEqual(spaces(result, ['Tablodan sonra', 'Yeni sayfada', 'Kesmeden sonra', 'Kutudan sonra']).map(([above]) => above),
        [12, 12, 12, 12]);
});

test('contextual spacing is settled first: what it drops doesn\'t cover the other paragraph\'s space', async () => {
    const contextual = '<w:contextualSpacing/>';
    const item = (text, more) => p(r(text), `<w:spacing w:before="120" w:after="240"/>${more}`);
    const result = await convertBody(item('Bir', contextual) + item('İki', '') + item('Üç', contextual));

    // The first drops its space after; the third its space before
    assert.deepEqual(spaces(result, ['Bir', 'İki', 'Üç']), [[6, 0], [6, 12], [0, 12]]);
});

const pageNumber = pPr => p('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>', pPr);
const headerPart = inner => ({ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner });

test('a header paragraph keeps its space before past a page number\'s that isn\'t written', async () => {
    const result = await convertBody(p(r('Metin')), {
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [headerPart(spaced('Büro', 0, 120) + pageNumber('<w:spacing w:before="0" w:after="400" w:line="600" w:lineRule="exact"/>') +
            spaced('Adres', 240, 0))]
    });

    // 12 pt between the two that are written; the page number's own line height isn't lost
    assert.deepEqual(spaces(result, ['Büro', 'Adres']), [[0, 6], [6, 0]]);
    assert.ok(!JSON.stringify(result.parsed.findings).includes('lineSpacing'));
});

test('a letterhead written in the body has its spaces settled once, and none with the text under it', async () => {
    const result = await convertBody(spaced('Metin', 480, 0), {
        sectPr: '<w:headerReference w:type="first" r:id="rIdHeader1"/><w:titlePg/>',
        parts: [headerPart(spaced('Büro', 0, 120) + spaced('Adres', 360, 400))]
    });

    assert.deepEqual(spaces(result, ['Büro', 'Adres', 'Metin']), [[0, 6], [12, 20], [24, 0]]);
});
