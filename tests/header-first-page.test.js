// Headers and footers of first pages, even pages and other sections: the UDF has a single <header>
// and <footer>, which the UYAP editor shows on every page. When a section has Different First Page
// (w:titlePg), or the settings turn on Different Odd & Even Pages (w:evenAndOddHeaders), and the
// first-page or even-page header or footer that applies is missing or empty, or a section has none at
// all, the converted one lands on pages where Word shows nothing: one document-level
// headerFooterOnEveryPage note. A first page's own header, a letterhead, opens that page's text.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, findingSummaries, textOf } = require('./helpers');

const p = runs => `<w:p>${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const BODY = p(r('Dilekçe metni'));

const part = (kind, inner, n = 1) => ({
    name: `${kind}${n}.xml`,
    root: kind === 'header' ? 'hdr' : 'ftr',
    type: kind,
    id: `rId${kind === 'header' ? 'Header' : 'Footer'}${n}`,
    inner
});
const reference = (kind, n = 1, type = 'default') =>
    `<w:${kind}Reference w:type="${type}" r:id="rId${kind === 'header' ? 'Header' : 'Footer'}${n}"/>`;
const sectionBreak = (sectPr, text = 'Birinci bölüm') => `<w:p><w:pPr><w:sectPr>${sectPr}</w:sectPr></w:pPr>${r(text)}</w:p>`;

const DEFAULT_HEADER = part('header', p(r('Dosya No: 2026/0000')));
const DEFAULT_FOOTER = part('footer', p(r('Sayfa')));
const EMPTY = '<w:p/>';

const NOTE = { code: 'headerFooterOnEveryPage', count: 1, examples: [] };
const HEADERS_FOOTERS = { code: 'headersFooters', count: 1, examples: [] };

const summaries = parsed => findingSummaries(parsed.findings);
const elementOf = (xml, name) => (new RegExp(`<${name}[ >][\\s\\S]*?</${name}>`).exec(xml) || [null])[0];

/** Convert, and check the written header and footer match the same document without w:titlePg / w:evenAndOddHeaders */
async function convertAndCompare(body, options) {
    const converted = await convertBody(body, options);
    const plain = await convertBody(body, {
        ...options,
        sectPr: (options.sectPr || '').replace(/<w:titlePg[^>]*\/>/g, ''),
        settings: options.settings === undefined ? undefined : options.settings.replace(/<w:evenAndOddHeaders[^>]*\/>/g, '')
    });
    assert.equal(converted.xml, plain.xml);
    return converted;
}

test('w:titlePg with an empty first-page header part gives the note, and the header is still written', async () => {
    const { parsed, xml } = await convertAndCompare(BODY, {
        sectPr: reference('header') + reference('header', 2, 'first') + '<w:titlePg/>',
        parts: [DEFAULT_HEADER, part('header', EMPTY, 2)]
    });
    assert.deepEqual(summaries(parsed), [NOTE]);
    assert.deepEqual(JSON.parse(JSON.stringify(parsed.findings))[0].occurrences, [{ example: '', location: { kind: 'document' } }]);
    assert.match(elementOf(xml, 'header'), /<paragraph/);
});

test('w:titlePg with no first-page reference in any section gives the note, for a header or a footer', async () => {
    for (const [refs, parts] of [
        [reference('header'), [DEFAULT_HEADER]],
        [reference('footer'), [DEFAULT_FOOTER]],
        [reference('header') + reference('footer'), [DEFAULT_HEADER, DEFAULT_FOOTER]]
    ]) {
        for (const titlePg of ['<w:titlePg/>', '<w:titlePg w:val="1"/>', '<w:titlePg w:val="true"/>', '<w:titlePg w:val="on"/>']) {
            const { parsed } = await convertAndCompare(BODY, { sectPr: refs + titlePg, parts });
            assert.deepEqual(summaries(parsed), [NOTE], refs + titlePg);
        }
    }
});

test('a first-page reference whose relationship is missing counts as no first-page header', async () => {
    const { parsed } = await convertAndCompare(BODY, {
        sectPr: reference('header') + '<w:headerReference w:type="first" r:id="rIdNowhere"/><w:titlePg/>',
        parts: [DEFAULT_HEADER]
    });
    assert.deepEqual(summaries(parsed), [NOTE]);
});

test('w:titlePg turned off gives no note', async () => {
    for (const titlePg of ['<w:titlePg w:val="0"/>', '<w:titlePg w:val="false"/>', '<w:titlePg w:val="off"/>']) {
        const { parsed } = await convertAndCompare(BODY, { sectPr: reference('header') + titlePg, parts: [DEFAULT_HEADER] });
        assert.deepEqual(summaries(parsed), [], titlePg);
    }
});

/** The text of each paragraph of a document: the header's, the body's and the footer's */
const written = ({ doc, content }) => Object.fromEntries(['header', 'body', 'footer'].map(place => [place,
    [...doc.querySelectorAll(place === 'body' ? 'elements > paragraph' : `${place} > paragraph`)]
        .map(el => [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join(''))]));
const LETTERHEAD = part('header', p(r('AV. AD SOYAD')) + p(r('Örnek Mah. No: 0')), 2);

test('a first page\'s own header opens the body\'s text, on that page only, before any page break', async () => {
    const body = '<w:p><w:pPr><w:pageBreakBefore/></w:pPr>' + r('Dilekçe metni') + '</w:p>' + p(r('Son'));
    const result = await convertBody(body, { sectPr: reference('header', 2, 'first') + '<w:titlePg/>', parts: [LETTERHEAD] });
    assert.deepEqual(written(result), { header: [], body: ['AV. AD SOYAD', 'Örnek Mah. No: 0', 'Dilekçe metni', 'Son'], footer: [] });
    assert.equal(result.doc.querySelectorAll('page-break').length, 0);
    assert.deepEqual(summaries(result.parsed), [], 'nothing is lost, and no page shows more than in Word');
});

test('a table in a first page\'s own header stays a table, as the body holds tables, with the text after it kept apart', async () => {
    const cell = inner => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
    const table = '<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>' +
        `<w:tr>${cell(p(r('Bir') + '<w:r><w:br w:type="page"/></w:r>' + r('İki')))}${cell(p(r('Büro')) + p(r('Adres')))}</w:tr></w:tbl>`;
    const { doc, content, parsed } = await convertBody(BODY, {
        sectPr: reference('header', 2, 'first') + '<w:titlePg/>', parts: [part('header', table + EMPTY, 2)] });
    assert.deepEqual([...doc.querySelector('elements').children].map(el => el.localName), ['table', 'paragraph', 'paragraph']);
    assert.deepEqual([...doc.querySelectorAll('cell')].map(el => [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join('|')),
        ['Bir|\n|İki', 'Büro|Adres']);
    assert.equal(doc.querySelectorAll('page-break').length, 0);
    assert.deepEqual(summaries(parsed), [], 'nothing is lost');

    // In a header of every page it is written as lines
    const everywhere = await convertBody(BODY, { sectPr: reference('header', 2), parts: [part('header', table + EMPTY, 2)] });
    assert.equal(everywhere.doc.querySelectorAll('table').length, 0);
    assert.deepEqual(summaries(everywhere.parsed), [HEADERS_FOOTERS]);
});

test('beside another header it is written too, with the note that the first page shows both', async () => {
    const result = await convertBody(BODY, {
        sectPr: reference('header') + reference('header', 2, 'first') + '<w:titlePg/>', parts: [DEFAULT_HEADER, LETTERHEAD] });
    assert.deepEqual(written(result), { header: ['Dosya No: 2026/0000'], body: ['AV. AD SOYAD', 'Örnek Mah. No: 0', 'Dilekçe metni'], footer: [] });
    assert.deepEqual(summaries(result.parsed), [NOTE]);
});

test('a first-page header that says what the other one says is written once, without a note', async () => {
    const { parsed } = await convertAndCompare(BODY, {
        sectPr: reference('header') + reference('header', 2, 'first') + '<w:titlePg/>',
        parts: [DEFAULT_HEADER, part('header', p(r('Dosya No:')  + r(' 2026/0000')), 2)]
    });
    assert.deepEqual(summaries(parsed), []);
});

test('its paragraphs don\'t count in the places notes give, and its list is a list of its own', async () => {
    const numPr = '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>';
    const numbering = '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>' +
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const { doc, parsed } = await convertBody(`<w:p>${numPr}${r('Madde')}<w:r><w:rPr><w:vanish/></w:rPr><w:t>Gizli</w:t></w:r></w:p>`, {
        numbering, sectPr: reference('header', 2, 'first') + '<w:titlePg/>', parts: [part('header', `<w:p>${numPr}${r('Antet')}</w:p>`, 2)] });
    const ids = [...doc.querySelectorAll('elements > paragraph')].map(el => el.getAttribute('ListId'));
    assert.equal(ids.length, 2);
    assert.notEqual(ids[0], ids[1]);
    const hidden = JSON.parse(JSON.stringify(parsed.findings)).find(({ code }) => code === 'hiddenText');
    assert.deepEqual(hidden.occurrences[0].location, { kind: 'paragraph', paragraph: 1 });
});

test('a first page\'s footer is the footer when there is no other, with the note that every page shows it', async () => {
    const result = await convertBody(BODY, { sectPr: reference('footer', 2, 'first') + '<w:titlePg/>', parts: [part('footer', p(r('Örnek Mah.')), 2)] });
    assert.deepEqual(written(result), { header: [], body: ['Dilekçe metni'], footer: ['Örnek Mah.'] });
    assert.deepEqual(summaries(result.parsed), [NOTE]);
});

test('a first-page reference to the converted part itself shows the same header: no note', async () => {
    const { parsed } = await convertAndCompare(BODY, {
        sectPr: reference('header') + reference('header', 1, 'first') + '<w:titlePg/>',
        parts: [DEFAULT_HEADER]
    });
    assert.deepEqual(summaries(parsed), []);
});

test('a later section inherits an earlier one\'s first-page header, and its own empty one wins', async () => {
    const body = sectionBreak(reference('header', 2, 'first')) + BODY;
    const inherited = await convertBody(body, { sectPr: reference('header') + '<w:titlePg/>', parts: [DEFAULT_HEADER, LETTERHEAD] });
    // It opens the page it stands on in Word, after the page break
    assert.deepEqual(written(inherited).body, ['Birinci bölüm', 'AV. AD SOYAD', 'Örnek Mah. No: 0', 'Dilekçe metni']);
    assert.match(inherited.xml, /Birinci bölümAV\. AD SOYAD/);
    assert.ok(inherited.xml.indexOf('<page-break') < inherited.xml.lastIndexOf('SpaceBelow="12.0"'));
    assert.deepEqual(summaries(inherited.parsed), [NOTE]);

    const own = await convertBody(body, {
        sectPr: reference('header') + reference('header', 3, 'first') + '<w:titlePg/>', parts: [DEFAULT_HEADER, LETTERHEAD, part('header', EMPTY, 3)] });
    assert.deepEqual(written(own).body, ['Birinci bölüm', 'Dilekçe metni']);
    assert.deepEqual(summaries(own.parsed), [NOTE], 'the first section never shows its first-page header');
});

test('a section before it that Word shows without the header gives the note: none of its own, or an empty first page', async () => {
    const setup = '<w:pgSz w:w="11906" w:h="16838"/>';
    const cover = await convertBody(sectionBreak(setup, 'Kapak') + BODY, { sectPr: reference('header') + setup, parts: [DEFAULT_HEADER] });
    assert.deepEqual(summaries(cover.parsed), [NOTE]);
    const titlePage = await convertBody(sectionBreak(reference('header') + '<w:titlePg/>', 'Kapak') + BODY, { sectPr: setup, parts: [DEFAULT_HEADER] });
    assert.deepEqual(summaries(titlePage.parsed), [NOTE]);
});

test('a part Word doesn\'t show gives no note: a first-page one without w:titlePg, an even-page one without the setting', async () => {
    const { parsed } = await convertAndCompare(BODY, {
        sectPr: reference('header') + reference('header', 2, 'first') + reference('header', 3, 'even'),
        parts: [DEFAULT_HEADER, LETTERHEAD, part('header', p(r('Çift')), 3)]
    });
    assert.deepEqual(summaries(parsed), []);
});

test('an even-page or other section\'s footer with only a page number, its result not stored, is noted as left out', async () => {
    const page = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
    const earlier = await convertBody(sectionBreak(reference('footer', 2)) + p(r('Dilekçenin uzun metni. '.repeat(20))), {
        sectPr: reference('footer', 3), parts: [part('footer', p(page), 2), part('footer', EMPTY, 3)] });
    assert.deepEqual(summaries(earlier.parsed), [HEADERS_FOOTERS]);
    const symbol = '<w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r>';
    const even = await convertBody(BODY, { sectPr: reference('footer') + reference('footer', 2, 'even'), settings: '<w:evenAndOddHeaders/>',
        parts: [DEFAULT_FOOTER, part('footer', p(symbol), 2)] });
    assert.deepEqual(summaries(even.parsed), [HEADERS_FOOTERS]);
});

// Which section's header and footer are written

const LONG = p(r('Dilekçenin uzun metni. '.repeat(20)));
const longSection = sectPr => sectionBreak(sectPr, 'Dilekçenin uzun metni. '.repeat(20));

test('the header of the section with the most text is written, not the short annex\'s; the other is noted', async () => {
    const result = await convertBody(longSection(reference('header', 2)) + p(r('Ek')), {
        sectPr: reference('header', 3), parts: [part('header', p(r('Dilekçe üstbilgisi')), 2), part('header', p(r('EK')), 3)] });
    assert.deepEqual(written(result).header, ['Dilekçe üstbilgisi']);
    assert.deepEqual(summaries(result.parsed), [HEADERS_FOOTERS]);
});

test('when its own is empty, another section\'s is written, with the note', async () => {
    const result = await convertBody(sectionBreak(reference('header', 2)) + LONG, {
        sectPr: reference('header', 3), parts: [part('header', p(r('Kapak üstbilgisi')), 2), part('header', EMPTY, 3)] });
    assert.deepEqual(written(result).header, ['Kapak üstbilgisi']);
    assert.deepEqual(summaries(result.parsed), [NOTE]);
});

test('a short section in the middle of a page doesn\'t supply the header: Word shows its page the one of the section the page starts in', async () => {
    const parts = [part('header', p(r('Görünen')), 2), part('header', p(r('Görünmeyen')), 3)];
    const continuous = '<w:type w:val="continuous"/>' + reference('header', 3);
    const short = await convertBody(sectionBreak(reference('header', 2), 'Giriş') + p(r('Biraz daha uzun bir son bölüm')), { sectPr: continuous, parts });
    assert.deepEqual(written(short).header, ['Görünen']);
    // One that runs on over the next pages does
    const long = await convertBody(sectionBreak(reference('header', 2), 'Giriş') + LONG.repeat(10), { sectPr: continuous, parts });
    assert.deepEqual(written(long).header, ['Görünmeyen']);
});

test('w:evenAndOddHeaders with an empty or missing even-page footer gives the note', async () => {
    for (const [refs, parts] of [
        [reference('footer') + reference('footer', 2, 'even'), [DEFAULT_FOOTER, part('footer', EMPTY, 2)]],
        [reference('footer'), [DEFAULT_FOOTER]]
    ]) {
        for (const setting of ['<w:evenAndOddHeaders/>', '<w:evenAndOddHeaders w:val="1"/>']) {
            const { parsed, xml } = await convertAndCompare(BODY, { sectPr: refs, settings: setting, parts });
            assert.deepEqual(summaries(parsed), [NOTE], refs + setting);
            assert.match(elementOf(xml, 'footer'), /<paragraph/);
        }
    }
});

test('an even-page reference changes nothing without w:evenAndOddHeaders, or with it turned off', async () => {
    for (const settings of [undefined, '', '<w:evenAndOddHeaders w:val="0"/>', '<w:evenAndOddHeaders w:val="false"/>']) {
        const { parsed } = await convertAndCompare(BODY, {
            sectPr: reference('footer') + reference('footer', 2, 'even'),
            settings,
            parts: [DEFAULT_FOOTER, part('footer', EMPTY, 2)]
        });
        assert.deepEqual(summaries(parsed), [], String(settings));
    }
});

test('an even-page footer with text under w:evenAndOddHeaders gives only headersFooters', async () => {
    const { parsed } = await convertAndCompare(BODY, {
        sectPr: reference('footer') + reference('footer', 2, 'even'),
        settings: '<w:evenAndOddHeaders/>',
        parts: [DEFAULT_FOOTER, part('footer', p(r('Çift sayfa')), 2)]
    });
    assert.deepEqual(summaries(parsed), [HEADERS_FOOTERS]);
});

test('no converted header or footer gives no note, whatever w:titlePg and w:evenAndOddHeaders say', async () => {
    for (const options of [
        { sectPr: '<w:titlePg/>', settings: '<w:evenAndOddHeaders/>' },
        // An empty default header writes no <header>
        { sectPr: reference('header') + '<w:titlePg/>', settings: '<w:evenAndOddHeaders/>', parts: [part('header', EMPTY)] }
    ]) {
        const { parsed, xml } = await convertAndCompare(BODY, options);
        assert.deepEqual(summaries(parsed), [], options.sectPr);
        assert.equal(elementOf(xml, 'header'), null);
        assert.equal(elementOf(xml, 'footer'), null);
    }
});

test('a hidden header is checked per kind: a converted footer with its own first-page footer needs no note for an unconverted header', async () => {
    // The header is empty (not converted), so its missing first-page header doesn't matter;
    // the footer has a first-page footer with text, which is headersFooters
    const { parsed } = await convertAndCompare(BODY, {
        sectPr: reference('header') + reference('footer') + reference('footer', 2, 'first') + '<w:titlePg/>',
        parts: [part('header', EMPTY), DEFAULT_FOOTER, part('footer', p(r('İlk sayfa')), 2)]
    });
    // There is no place for a first page's footer beside the other one: the note names its text
    assert.deepEqual(summaries(parsed), [{ ...HEADERS_FOOTERS, examples: ['İlk sayfa'] }]);
});

test('both a first-page and an even-page gap still give one note for the document', async () => {
    const { parsed } = await convertAndCompare(BODY, {
        sectPr: reference('header') + reference('footer') + '<w:titlePg/>',
        settings: '<w:evenAndOddHeaders/>',
        parts: [DEFAULT_HEADER, DEFAULT_FOOTER]
    });
    assert.deepEqual(summaries(parsed), [NOTE]);
});
