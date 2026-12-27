// Paper size: the UDF documents only A4 (<pageFormat mediaSizeName="1">), so the generator always
// writes A4. A document whose main section's page isn't A4, either way round, is reported once for the whole
// document (paperSize), and the <pageFormat> written stays exactly as it was.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, findingSummaries } = require('./helpers');

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const BODY = p(r('Metin'));

const pgSz = (w, h, orient = '') => `<w:pgSz w:w="${w}" w:h="${h}"${orient ? ` w:orient="${orient}"` : ''}/>`;
const MARGINS = '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>';

// The <pageFormat> these margins give on a portrait and a landscape page, as written before paperSize
const PORTRAIT_PAGE_FORMAT = '<pageFormat mediaSizeName="1" leftMargin="72.0" rightMargin="72.0" topMargin="72.0" ' +
    'bottomMargin="72.0" paperOrientation="1" headerFOffset="35.4" footerFOffset="35.4" />';
const LANDSCAPE_PAGE_FORMAT = PORTRAIT_PAGE_FORMAT.replace('paperOrientation="1"', 'paperOrientation="0"');

const pageFormatOf = xml => /<pageFormat [^>]*\/>/.exec(xml)[0];
const paperSizeFindings = parsed => findingSummaries(parsed.findings).filter(({ code }) => code === 'paperSize');

test('a final section of Letter, Legal or A5 gives one document-level paperSize note naming the size', async () => {
    for (const [size, example, pageFormat] of [
        [pgSz(12240, 15840), 'Letter (21.59 × 27.94 cm)', PORTRAIT_PAGE_FORMAT],
        [pgSz(12240, 20160), 'Legal (21.59 × 35.56 cm)', PORTRAIT_PAGE_FORMAT],
        [pgSz(8391, 11906), 'A5 (14.8 × 21 cm)', PORTRAIT_PAGE_FORMAT],
        [pgSz(15840, 12240, 'landscape'), 'Letter (27.94 × 21.59 cm)', LANDSCAPE_PAGE_FORMAT]
    ]) {
        const { parsed, xml } = await convertBody(BODY, { sectPr: size + MARGINS });
        assert.deepEqual(JSON.parse(JSON.stringify(parsed.findings)), [{ code: 'paperSize', count: 1, examples: [example],
            occurrences: [{ example, location: { kind: 'document' } }] }], size);
        assert.equal(pageFormatOf(xml), pageFormat, size);
    }
});

test('other named sizes are named, and an unnamed size gives just its dimensions in cm', async () => {
    for (const [size, example] of [
        [pgSz(16838, 23811), 'A3 (29.7 × 42 cm)'],
        [pgSz(10318, 14570), 'B5 (JIS) (18.2 × 25.7 cm)'],
        [pgSz(10440, 15120), 'Executive (18.42 × 26.67 cm)'],
        [pgSz(7920, 12240), '13.97 × 21.59 cm'],
        // Sizes written in other units are read the same way
        [pgSz('8.5in', '11in'), 'Letter (21.59 × 27.94 cm)'],
        [pgSz('148mm', '210mm'), 'A5 (14.8 × 21 cm)']
    ]) {
        const { parsed, xml } = await convertBody(BODY, { sectPr: size + MARGINS });
        assert.deepEqual(paperSizeFindings(parsed), [{ code: 'paperSize', count: 1, examples: [example] }], size);
        assert.equal(pageFormatOf(xml), PORTRAIT_PAGE_FORMAT, size);
    }
});

test('A4 either way round, and sizes within about 1 mm of it, give no paperSize note', async () => {
    for (const [size, pageFormat] of [
        [pgSz(11906, 16838), PORTRAIT_PAGE_FORMAT],
        [pgSz(16838, 11906, 'landscape'), LANDSCAPE_PAGE_FORMAT],
        [pgSz(16838, 11906), LANDSCAPE_PAGE_FORMAT],
        [pgSz(11907, 16839), PORTRAIT_PAGE_FORMAT],
        [pgSz(11900, 16840), PORTRAIT_PAGE_FORMAT],
        [pgSz('210mm', '297mm'), PORTRAIT_PAGE_FORMAT]
    ]) {
        const { parsed, xml } = await convertBody(BODY, { sectPr: size + MARGINS });
        assert.deepEqual(findingSummaries(parsed.findings), [], size);
        assert.equal(pageFormatOf(xml), pageFormat, size);
    }
    // Just past the tolerance is no longer A4
    const { parsed } = await convertBody(BODY, { sectPr: pgSz(11906, 16938) + MARGINS });
    assert.deepEqual(paperSizeFindings(parsed), [{ code: 'paperSize', count: 1, examples: ['21 × 29.88 cm'] }]);
});

test('no w:pgSz, or one without a readable width or height, gives no paperSize note', async () => {
    for (const sectPr of [MARGINS, '<w:pgSz/>' + MARGINS, '<w:pgSz w:w="12240"/>' + MARGINS, '<w:pgSz w:h="15840"/>' + MARGINS,
        pgSz('geniş', 15840) + MARGINS, pgSz(12240, '') + MARGINS, pgSz(0, 15840) + MARGINS]) {
        const { parsed, xml } = await convertBody(BODY, { sectPr });
        assert.deepEqual(findingSummaries(parsed.findings), [], sectPr);
        assert.equal(pageFormatOf(xml), PORTRAIT_PAGE_FORMAT, sectPr);
    }
    // No final section at all
    const { parsed } = await convertBody(BODY);
    assert.deepEqual(paperSizeFindings(parsed), []);
});

test('a short Letter section before a longer A4 one gives only its sectionLayout note', async () => {
    const body = p(r('Birinci'), `<w:sectPr>${pgSz(12240, 15840)}${MARGINS}</w:sectPr>`) + p(r('İkinci bölümün daha uzun metni'));
    const { parsed, xml } = await convertBody(body, { sectPr: pgSz(11906, 16838) + MARGINS });
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'sectionLayout', count: 1, examples: ['Birinci'] }]);
    assert.equal(pageFormatOf(xml), PORTRAIT_PAGE_FORMAT);
});

test('a short A4 section before a longer Letter one gives both notes', async () => {
    const body = p(r('Birinci'), `<w:sectPr>${pgSz(11906, 16838)}${MARGINS}</w:sectPr>`) + p(r('İkinci bölümün daha uzun metni'));
    const { parsed } = await convertBody(body, { sectPr: pgSz(12240, 15840) + MARGINS });
    assert.deepEqual(findingSummaries(parsed.findings), [
        { code: 'sectionLayout', count: 1, examples: ['Birinci'] },
        { code: 'paperSize', count: 1, examples: ['Letter (21.59 × 27.94 cm)'] }
    ]);
});
