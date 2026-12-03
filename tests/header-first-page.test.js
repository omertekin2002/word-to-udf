// Headers and footers Word leaves off some pages: the UDF has a single <header> and <footer>,
// which the UYAP editor shows on every page. When the final section has Different First Page
// (w:titlePg) or the settings turn on Different Odd & Even Pages (w:evenAndOddHeaders), and the
// first-page or even-page header or footer that applies is missing or empty, the converted one
// lands on pages where Word shows nothing: one document-level headerFooterOnEveryPage note. The
// written UDF stays exactly as before.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, findingSummaries } = require('./helpers');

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

test('a first-page header with text gives only headersFooters, not both notes', async () => {
    const { parsed, xml } = await convertAndCompare(BODY, {
        sectPr: reference('header') + reference('header', 2, 'first') + '<w:titlePg/>',
        parts: [DEFAULT_HEADER, part('header', p(r('Antet')), 2)]
    });
    assert.deepEqual(summaries(parsed), [HEADERS_FOOTERS]);
    assert.match(xml, /Dosya No: 2026\/0000/);
    assert.doesNotMatch(xml, /Antet/);
});

test('a first-page reference to the converted part itself shows the same header: no note', async () => {
    const { parsed } = await convertAndCompare(BODY, {
        sectPr: reference('header') + reference('header', 1, 'first') + '<w:titlePg/>',
        parts: [DEFAULT_HEADER]
    });
    assert.deepEqual(summaries(parsed), []);
});

test('the final section inherits an earlier section\'s first-page header: no new note with text, the note when empty', async () => {
    for (const [inner, expected] of [[p(r('Antet')), [HEADERS_FOOTERS]], [EMPTY, [NOTE]]]) {
        const body = sectionBreak(reference('header', 2, 'first')) + BODY;
        const { parsed } = await convertAndCompare(body, {
            sectPr: reference('header') + '<w:titlePg/>',
            parts: [DEFAULT_HEADER, part('header', inner, 2)]
        });
        assert.deepEqual(summaries(parsed), expected, inner);
    }
});

test('the final section\'s own first-page header wins over an earlier section\'s', async () => {
    // The final section's own empty part applies, though the earlier section's has text
    const body = sectionBreak(reference('header', 2, 'first')) + BODY;
    const { parsed } = await convertAndCompare(body, {
        sectPr: reference('header') + reference('header', 3, 'first') + '<w:titlePg/>',
        parts: [DEFAULT_HEADER, part('header', p(r('Antet')), 2), part('header', EMPTY, 3)]
    });
    assert.deepEqual(summaries(parsed), [HEADERS_FOOTERS, NOTE]);
});

test('only the final section\'s w:titlePg counts', async () => {
    const body = sectionBreak('<w:titlePg/>') + BODY;
    const { parsed } = await convertAndCompare(body, { sectPr: reference('header'), parts: [DEFAULT_HEADER] });
    assert.deepEqual(summaries(parsed), []);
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
    assert.deepEqual(summaries(parsed), [HEADERS_FOOTERS]);
});

test('both a first-page and an even-page gap still give one note for the document', async () => {
    const { parsed } = await convertAndCompare(BODY, {
        sectPr: reference('header') + reference('footer') + '<w:titlePg/>',
        settings: '<w:evenAndOddHeaders/>',
        parts: [DEFAULT_HEADER, DEFAULT_FOOTER]
    });
    assert.deepEqual(summaries(parsed), [NOTE]);
});
