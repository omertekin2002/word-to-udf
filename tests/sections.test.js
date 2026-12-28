// Page flow and section layout: a section break that starts the next section on a new page, and a
// paragraph set to start on a new page (Page break before), each write a <page-break>, the way a
// manual page break does; a section layout the single <pageFormat> can't keep is reported
// (sectionLayout).
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const PAGE_BREAK = '<w:r><w:br w:type="page"/></w:r>';
const footnoteRef = id => `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;

// A section's w:type, which says how that section starts after the previous one
const type = value => `<w:type w:val="${value}"/>`;
// A paragraph that ends a section: the section's w:sectPr in its w:pPr
const sectionEnd = (text, inner = '', pPr = '') => p(r(text), `${pPr}<w:sectPr>${inner}</w:sectPr>`);

const A4_PORTRAIT = '<w:pgSz w:w="11906" w:h="16838"/>';
const A4_LANDSCAPE = '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>';
const margins = (top = 1440, right = 1440, bottom = 1440, left = 1440) =>
    `<w:pgMar w:top="${top}" w:right="${right}" w:bottom="${bottom}" w:left="${left}" w:header="708" w:footer="708" w:gutter="0"/>`;
const PORTRAIT_SETUP = A4_PORTRAIT + margins();
const columns = (num, inner = '') => `<w:cols w:num="${num}" w:space="708">${inner}</w:cols>`;

const PAGE_BREAK_BEFORE = '<w:pageBreakBefore/>';
const paragraphStyle = (id, pPr, basedOn = '') => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/>` +
    `${basedOn ? `<w:basedOn w:val="${basedOn}"/>` : ''}<w:pPr>${pPr}</w:pPr></w:style>`;
const pStyle = id => `<w:pStyle w:val="${id}"/>`;

/** The body's elements in order: 'page-break', or a paragraph's or table's text */
function order({ doc, content }) {
    return [...doc.querySelector('elements').children].map(el => el.localName === 'page-break'
        ? 'page-break'
        : [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join(''));
}

const sectionLayout = parsed => findingSummaries(parsed.findings).find(finding => finding.code === 'sectionLayout');
const occurrences = parsed => JSON.parse(JSON.stringify(parsed.findings))
    .filter(finding => finding.code === 'sectionLayout').flatMap(finding => finding.occurrences);

// Section breaks

test('a section break whose next section starts on a new page writes a page break', async () => {
    for (const sectPr of [type('nextPage') + PORTRAIT_SETUP, PORTRAIT_SETUP, undefined]) {
        const result = await convertBody(p(r('Before')) + sectionEnd('End', PORTRAIT_SETUP) + p(r('After')), { sectPr });
        assert.deepEqual(order(result), ['Before', 'End', 'page-break', 'After'], `final sectPr ${sectPr}`);
        assert.equal(sectionLayout(result.parsed), undefined);
    }
});

test('a continuous section break writes no page break, nor does a next-column one after columns', async () => {
    for (const [start, before] of [['continuous', ''], ['continuous', columns(2)], ['nextColumn', columns(2)]]) {
        const result = await convertBody(p(r('Before')) + sectionEnd('End', PORTRAIT_SETUP + before) + p(r('After')),
            { sectPr: type(start) + PORTRAIT_SETUP });
        assert.deepEqual(order(result), ['Before', 'End', 'After'], start);
    }
});

test('the break type is the w:type of the section that starts after the break, not of the one it ends', async () => {
    // The first section's own w:type says how it starts, which is the start of the document
    const continuousFirst = await convertBody(sectionEnd('End', type('continuous') + PORTRAIT_SETUP) + p(r('After')),
        { sectPr: type('nextPage') + PORTRAIT_SETUP });
    assert.deepEqual(order(continuousFirst), ['End', 'page-break', 'After']);

    // Three sections: the second break's type is in the final w:sectPr, the first break's in the second section's
    const three = await convertBody(sectionEnd('One', PORTRAIT_SETUP) + sectionEnd('Two', type('continuous') + PORTRAIT_SETUP) +
        p(r('Three')), { sectPr: PORTRAIT_SETUP });
    assert.deepEqual(order(three), ['One', 'Two', 'page-break', 'Three']);
});

test('a section break that ends the document writes no trailing page break', async () => {
    const result = await convertBody(p(r('Before')) + sectionEnd('End', PORTRAIT_SETUP), { sectPr: PORTRAIT_SETUP });
    assert.deepEqual(order(result), ['Before', 'End']);
});

test('a section break before a table breaks the page before the table', async () => {
    const table = `<w:tbl><w:tr><w:tc>${p(r('Hücre'))}</w:tc></w:tr></w:tbl>`;
    const result = await convertBody(sectionEnd('End', PORTRAIT_SETUP) + table, { sectPr: PORTRAIT_SETUP });
    assert.deepEqual(order(result), ['End', 'page-break', 'Hücre']);
});

test('a section break in a block-level content control is still a section break', async () => {
    const result = await convertBody(`<w:sdt><w:sdtContent>${sectionEnd('End', PORTRAIT_SETUP)}</w:sdtContent></w:sdt>` +
        p(r('After')), { sectPr: PORTRAIT_SETUP });
    assert.deepEqual(order(result), ['End', 'page-break', 'After']);
});

// Page break before

test('a paragraph with Page break before starts on a new page', async () => {
    const result = await convertBody(p(r('Önce')) + p(r('EKLER'), PAGE_BREAK_BEFORE) + p(r('Sonra')));
    assert.deepEqual(order(result), ['Önce', 'page-break', 'EKLER', 'Sonra']);
});

test('Page break before comes from the paragraph style and its w:basedOn chain, and the paragraph can turn it off', async () => {
    const styles = paragraphStyle('Ekler', PAGE_BREAK_BEFORE) + paragraphStyle('EklerAlt', '<w:jc w:val="center"/>', 'Ekler');
    const result = await convertBody(p(r('Önce')) + p(r('Stil'), pStyle('Ekler')) + p(r('Miras'), pStyle('EklerAlt')) +
        p(r('Kapalı'), pStyle('Ekler') + '<w:pageBreakBefore w:val="0"/>') +
        p(r('Yanlış'), pStyle('Ekler') + '<w:pageBreakBefore w:val="false"/>'), { styles });
    assert.deepEqual(order(result), ['Önce', 'page-break', 'Stil', 'page-break', 'Miras', 'Kapalı', 'Yanlış']);
});

test('the body\'s first paragraph never gets a page break before it', async () => {
    const result = await convertBody(p(r('İlk'), PAGE_BREAK_BEFORE) + p(r('İkinci')));
    assert.deepEqual(order(result), ['İlk', 'İkinci']);
});

test('a paragraph in a table cell or a text box never gets a page break before it', async () => {
    const table = `<w:tbl><w:tr><w:tc>${p(r('Hücre bir')) + p(r('Hücre iki'), PAGE_BREAK_BEFORE)}</w:tc></w:tr></w:tbl>`;
    const textBox = '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor><wp:extent cx="1" cy="1"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:txbx>' +
        `<w:txbxContent>${p(r('Kutu'), PAGE_BREAK_BEFORE)}</w:txbxContent>` +
        '</wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>';
    const result = await convertBody(p(r('Önce')) + table + p(r('Çapa') + textBox));
    assert.deepEqual(order(result), ['Önce', 'Hücre birHücre iki', 'Çapa', 'Kutu']);
});

// No doubled breaks

test('a manual page break followed by a section break or a page-break-before paragraph writes one page break', async () => {
    const sectionAfter = await convertBody(p(r('Önce')) + p(PAGE_BREAK, `<w:sectPr>${PORTRAIT_SETUP}</w:sectPr>`) + p(r('Sonra')),
        { sectPr: PORTRAIT_SETUP });
    assert.deepEqual(order(sectionAfter), ['Önce', 'page-break', 'Sonra']);

    const breakBeforeAfter = await convertBody(p(r('Önce')) + p(PAGE_BREAK) + p(r('EKLER'), PAGE_BREAK_BEFORE));
    assert.deepEqual(order(breakBeforeAfter), ['Önce', 'page-break', 'EKLER']);

    const textThenBreak = await convertBody(p(r('Önce') + PAGE_BREAK) + p(r('EKLER'), PAGE_BREAK_BEFORE));
    assert.deepEqual(order(textThenBreak), ['Önce', 'page-break', 'EKLER']);
});

test('a section break followed by a page-break-before paragraph writes one page break', async () => {
    const result = await convertBody(sectionEnd('End', PORTRAIT_SETUP) + p(r('EKLER'), PAGE_BREAK_BEFORE), { sectPr: PORTRAIT_SETUP });
    assert.deepEqual(order(result), ['End', 'page-break', 'EKLER']);
});

test('a footnote referenced before a section break is written before its page break', async () => {
    const result = await convertBody(p(r('Metin') + footnoteRef(1)) + sectionEnd('End', PORTRAIT_SETUP) + p(r('Sonra')), {
        sectPr: PORTRAIT_SETUP,
        footnotes: { 1: p(r('Dipnot')) }
    });
    const children = order(result);
    assert.equal(children[0], 'Metin1');
    assert.equal(children[1], 'End');
    const pageBreak = children.indexOf('page-break');
    assert.ok(children.slice(2, pageBreak).some(text => text.includes('Dipnot')), 'the footnote comes before the page break');
    assert.deepEqual(children.slice(pageBreak + 1), ['Sonra']);
    assert.equal(children.filter(child => child === 'page-break').length, 1);
});

// sectionLayout

// The text of a document's main section, the longest, whose page setup is written
const LONGEST = 'Bu bölüm belgenin en uzun bölümüdür';

test('a short landscape section in a portrait document is reported where its section ends', async () => {
    const result = await convertBody(p(r('Dilekçe')) + sectionEnd('Ek tablo', A4_LANDSCAPE + margins()) + p(r(LONGEST)),
        { sectPr: PORTRAIT_SETUP });
    assert.deepEqual(sectionLayout(result.parsed), { code: 'sectionLayout', count: 1, examples: ['Ek tablo'] });
    assert.deepEqual(occurrences(result.parsed), [{ example: 'Ek tablo', location: { kind: 'paragraph', paragraph: 2 } }]);
    assert.deepEqual(order(result), ['Dilekçe', 'Ek tablo', 'page-break', LONGEST]);
});

test('an earlier section with different margins is reported; the same margins written in other units are not', async () => {
    const different = await convertBody(sectionEnd('Bölüm', A4_PORTRAIT + margins(1440, 1440, 1440, 2268)) + p(r(LONGEST)),
        { sectPr: PORTRAIT_SETUP });
    assert.deepEqual(sectionLayout(different.parsed), { code: 'sectionLayout', count: 1, examples: ['Bölüm'] });

    const same = await convertBody(sectionEnd('Bölüm',
        '<w:pgSz w:w="595.3pt" w:h="841.9pt"/><w:pgMar w:top="1in" w:right="2.54cm" w:bottom="72pt" w:left="25.4mm"/>') +
        p(r('Son')), { sectPr: PORTRAIT_SETUP });
    assert.equal(sectionLayout(same.parsed), undefined);
});

test('page setups that differ only by rounding are one layout; a real difference is still reported', async () => {
    const all = value => margins(value, value, value, value);
    const reported = async setup =>
        sectionLayout((await convertBody(sectionEnd('Bölüm', setup) + p(r(LONGEST)), { sectPr: A4_PORTRAIT + all(1417) })).parsed) !== undefined;
    const size = (w, h) => `<w:pgSz w:w="${w}" w:h="${h}"/>`;
    for (const [setup, expected] of [
        [A4_PORTRAIT + margins(1417, 1417, 1418, 1417), false],
        [A4_PORTRAIT + margins(1417, 1427, 1417, 1407), false],
        [size(11907, 16840) + all(1417), false],
        [A4_PORTRAIT + margins(1417, 1417, 1417, 1428), true],
        // 0.5 cm, US Letter, and A4 turned
        [A4_PORTRAIT + margins(1417, 1417, 1134, 1417), true],
        [size(12240, 15840) + all(1417), true],
        [A4_LANDSCAPE + all(1417), true]
    ]) assert.equal(await reported(setup), expected, setup);

    // Sections a twip apart weigh together against the landscape one, and the margins written are one section's own
    const { doc } = await convertBody(sectionEnd('x'.repeat(40), A4_PORTRAIT + all(1417)) +
        sectionEnd('y'.repeat(50), A4_LANDSCAPE + all(1417)) + p(r('z'.repeat(30))), { sectPr: A4_PORTRAIT + margins(1427, 1427, 1427, 1427) });
    const pageFormat = doc.querySelector('pageFormat');
    assert.equal(pageFormat.getAttribute('paperOrientation'), '1');
    assert.deepEqual(['leftMargin', 'rightMargin'].map(name => Math.round(Number(pageFormat.getAttribute(name)))), [71, 71]);
});

test('a section with more than one column is reported, the final one for the whole document', async () => {
    const earlier = await convertBody(sectionEnd('İki sütun', PORTRAIT_SETUP + columns(2)) + p(r('Son')), { sectPr: PORTRAIT_SETUP });
    assert.deepEqual(occurrences(earlier.parsed), [{ example: 'İki sütun', location: { kind: 'paragraph', paragraph: 1 } }]);

    const colChildren = await convertBody(sectionEnd('Sütunlar', PORTRAIT_SETUP +
        '<w:cols w:equalWidth="0"><w:col w:w="4000" w:space="708"/><w:col w:w="4000"/></w:cols>') + p(r('Son')),
    { sectPr: PORTRAIT_SETUP });
    assert.deepEqual(sectionLayout(colChildren.parsed), { code: 'sectionLayout', count: 1, examples: ['Sütunlar'] });

    const final = await convertBody(p(r('Metin')), { sectPr: PORTRAIT_SETUP + columns(2) });
    assert.deepEqual(occurrences(final.parsed), [{ example: '', location: { kind: 'document' } }]);
});

test('an odd- or even-page section break is written as a plain page break and reported', async () => {
    for (const start of ['oddPage', 'evenPage']) {
        const result = await convertBody(p(r('Dilekçe')) + sectionEnd('Bitiş', PORTRAIT_SETUP) + p(r('EKLER')),
            { sectPr: type(start) + PORTRAIT_SETUP });
        assert.deepEqual(order(result), ['Dilekçe', 'Bitiş', 'page-break', 'EKLER'], start);
        assert.deepEqual(occurrences(result.parsed), [{ example: 'Bitiş', location: { kind: 'paragraph', paragraph: 2 } }], start);
    }
});

test('sectionLayout is counted once per section', async () => {
    const result = await convertBody(sectionEnd('Bir', A4_LANDSCAPE + margins(720) + columns(2)) + sectionEnd('İki', A4_LANDSCAPE) +
        p(r(LONGEST)), { sectPr: type('oddPage') + PORTRAIT_SETUP + columns(3) });
    assert.deepEqual(sectionLayout(result.parsed), { code: 'sectionLayout', count: 3, examples: ['Bir', 'İki'] });
});

test('sections that share the final section\'s setup, or a single one-column section, report nothing', async () => {
    const shared = await convertBody(sectionEnd('Bir', PORTRAIT_SETUP + columns(1)) + sectionEnd('İki', PORTRAIT_SETUP) +
        p(r('Son')), { sectPr: type('nextPage') + PORTRAIT_SETUP + columns(1) });
    assert.deepEqual(findingSummaries(shared.parsed.findings), []);

    const single = await convertBody(p(r('Metin')), { sectPr: PORTRAIT_SETUP + '<w:cols w:space="708"/>' });
    assert.deepEqual(findingSummaries(single.parsed.findings), []);

    // A section break with no page setup of its own has nothing to compare
    const bare = await convertBody(sectionEnd('Bir') + p(r('Son')), { sectPr: PORTRAIT_SETUP });
    assert.deepEqual(findingSummaries(bare.parsed.findings), []);
});

test('a paragraph left out with its deleted mark writes no section break and reports nothing', async () => {
    const deletedMark = '<w:rPr><w:del w:id="1" w:author="Y"/></w:rPr>';
    const result = await convertBody(p(r('Önce')) +
        p('', `${deletedMark}<w:sectPr>${A4_LANDSCAPE}</w:sectPr>`) + p(r('Sonra')), { sectPr: PORTRAIT_SETUP });
    assert.deepEqual(order(result), ['Önce', 'Sonra']);
    assert.equal(sectionLayout(result.parsed), undefined);
});

// The main section: the one page setup written is the one most of the text is laid out in

const pageFormat = xml => /<pageFormat [^>]*\/>/.exec(xml)[0];
const orientation = ({ xml }) => /paperOrientation="(\d)"/.exec(pageFormat(xml))[1];

test('a short landscape annex at the end leaves the petition portrait, and is reported where it starts', async () => {
    const result = await convertBody(p(r(LONGEST)) + sectionEnd('İmza', PORTRAIT_SETUP) + p('') + p(r('Ek tablo')),
        { sectPr: A4_LANDSCAPE + margins() });
    assert.equal(orientation(result), '1');
    assert.deepEqual(occurrences(result.parsed), [{ example: 'Ek tablo', location: { kind: 'paragraph', paragraph: 3 } }]);
    assert.deepEqual(order(result), [LONGEST, 'İmza', 'page-break', '\u200B', 'Ek tablo']);
});

test('sections with one page setup count together, a table and a picture count, and the first of equals wins', async () => {
    const split = await convertBody(sectionEnd(LONGEST, PORTRAIT_SETUP) + sectionEnd('Ek tablo uzun, daha da uzun bir ek tablodur bu', A4_LANDSCAPE + margins()) +
        p(r(LONGEST)), { sectPr: PORTRAIT_SETUP });
    assert.equal(orientation(split), '1');

    const table = `<w:tbl><w:tr><w:tc>${p(r(LONGEST))}</w:tc></w:tr></w:tbl>`;
    const annex = await convertBody(sectionEnd('Kısa', PORTRAIT_SETUP) + table, { sectPr: A4_LANDSCAPE + margins() });
    assert.equal(orientation(annex), '0');

    const equal = await convertBody(sectionEnd('Bir', PORTRAIT_SETUP) + p(r('İki')), { sectPr: A4_LANDSCAPE + margins() });
    assert.equal(orientation(equal), '1');
});

test('the orientation is the page\'s real one when w:orient says otherwise', async () => {
    for (const [pgSz, expected] of [['<w:pgSz w:w="11906" w:h="16838" w:orient="landscape"/>', '1'],
        ['<w:pgSz w:w="16838" w:h="11906"/>', '0'], ['<w:pgSz w:orient="landscape"/>', '0']]) {
        assert.equal(orientation(await convertBody(p(r('Metin')), { sectPr: pgSz + margins() })), expected, pgSz);
    }
});

test('a section Word can\'t go on with on the same page starts a new one: another orientation, or a next column after one column', async () => {
    const turned = await convertBody(sectionEnd('Dilekçe', PORTRAIT_SETUP) + p(r('Tablo')), { sectPr: type('continuous') + A4_LANDSCAPE + margins() });
    assert.deepEqual(order(turned), ['Dilekçe', 'page-break', 'Tablo']);
    const nextColumn = await convertBody(sectionEnd('Bir', PORTRAIT_SETUP) + p(r('İki')), { sectPr: type('nextColumn') + PORTRAIT_SETUP });
    assert.deepEqual(order(nextColumn), ['Bir', 'page-break', 'İki']);
    // Other margins or paper sizes go on
    const margin = await convertBody(sectionEnd('Bir', PORTRAIT_SETUP) + p(r('İki')), { sectPr: type('continuous') + A4_PORTRAIT + margins(720) });
    assert.deepEqual(order(margin), ['Bir', 'İki']);
});

test('a column break starts a page in a section with one column, whatever the other sections have', async () => {
    const COLUMN_BREAK = '<w:r><w:br w:type="column"/></w:r>';
    const body = p(r('Bir') + COLUMN_BREAK + r('İki')) + sectionEnd('Üç', PORTRAIT_SETUP) + p(r('Sol') + COLUMN_BREAK + r('Sağ'));
    const result = await convertBody(body, { sectPr: type('continuous') + PORTRAIT_SETUP + columns(2) });
    assert.deepEqual(order(result), ['Bir', 'page-break', 'İki', 'Üç', 'Sol\nSağ']);
});

test('margins and offsets a document leaves out are an inch and half an inch; the ones it sets stay, 0 too, with the gutter added', async () => {
    const expected = (left, right, top, header) => `<pageFormat mediaSizeName="1" leftMargin="${left}" rightMargin="${right}" topMargin="${top}" ` +
        `bottomMargin="72.0" paperOrientation="1" headerFOffset="${header}" footerFOffset="36.0" />`;
    for (const [sectPr, format] of [
        [undefined, expected('72.0', '72.0', '72.0', '36.0')],
        [A4_PORTRAIT, expected('72.0', '72.0', '72.0', '36.0')],
        ['<w:pgMar w:top="0" w:right="1000" w:header="0" w:gutter="200"/>', expected('82.0', '50.0', '0.0', '0.0')]
    ]) {
        const { xml } = await convertBody(p(r('Metin')), { sectPr });
        assert.equal(pageFormat(xml), format, sectPr);
    }
});
