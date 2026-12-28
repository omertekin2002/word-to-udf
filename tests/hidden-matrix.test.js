/**
 * What a reader can't see, however a document hides it and wherever it stands, is never made visible without a note, and
 * no note quotes it; what can be seen is written so, without a note that says otherwise. The ways and places are in
 * helpers/hidden-docx.js and helpers/hidden-pdf.js.
 */

const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, loadConverter } = require('./helpers');
const { convertPdf, PdfPage, buildPdf } = require('./helpers/pdf');
const { shownIn } = require('./helpers/visibility');
const docx = require('./helpers/hidden-docx');
const pdf = require('./helpers/hidden-pdf');

const { p, r } = docx;

const DOCX_NOTES = ['hiddenText', 'sameColorText', 'doubtfulText', 'tinyText', 'coveredText', 'clippedText'];
const PDF_NOTES = ['pdfCoveredText', 'pdfWhiteText', 'pdfCutText', 'pdfFadedText', 'pdfTinyText'];
const tells = (findings, word) => JSON.stringify(findings).toLocaleLowerCase('tr').includes(word.toLocaleLowerCase('tr'));

/**
 * The cases one of the tests below looks at, together all: every way in the first place, and each way in every seventh
 * of the others, shifted from way to way, so that every place meets many ways and no test takes long
 */
function sample(cases) {
    const first = cases[0][1];
    const [ways, places] = [0, 1].map(i => [...new Set(cases.map(([name]) => name.split(' / ')[i]))]);
    return cases.filter(([name, place]) => place === first || (ways.indexOf(name.split(' / ')[0]) + places.indexOf(place)) % 7 === 0);
}

test('in a Word document, words a reader can\'t see stay unseen or are noted, and no note quotes them', async () => {
    const failures = [];
    for (const [name, place, way] of sample(docx.hiddenCases())) {
        const result = await convertBody(...docx.hiddenDocx(place, way));
        const { findings } = result.parsed;
        const state = shownIn(result, docx.SECRET);
        const notes = Array.from(findings, ({ code }) => code).filter(code => DOCX_NOTES.includes(code));
        const fail = why => failures.push(`${name}: ${why} (${state}; ${notes})`);
        if (way.sees) {
            if (state !== 'shown') fail('withheld');
            if (notes.length > 0) fail('noted though it can be seen');
        } else {
            if (state === 'shown' && !way.clips) fail('made visible');
            if (notes.length === 0 && !way.removed) fail('no note');
            if (tells(findings, docx.SECRET)) fail('quoted');
        }
        if (!way.whole && shownIn(result, docx.NEAR) !== 'shown') fail('the words beside it are lost');
        if (shownIn(result, docx.FAR) !== 'shown') fail('the next paragraph is lost');
    }
    assert.deepEqual(failures, []);
});

test('in a PDF, words a reader can\'t see are left out or noted, and no note quotes them', async () => {
    const failures = [];
    for (const [name, place, way] of sample(pdf.hiddenPdfCases())) {
        const result = await convertPdf(pdf.hiddenPdf(place, way));
        const state = shownIn(result, pdf.SECRET);
        const notes = result.codes.filter(code => PDF_NOTES.includes(code));
        const fail = why => failures.push(`${name}: ${why} (${state}; ${notes})`);
        if (way.sees) {
            if (state !== 'shown') fail('withheld');
            if (notes.length > 0) fail('noted though it can be seen');
        } else {
            if (state === 'shown' && !(way.isNear && notes.includes('pdfFadedText'))) fail('made visible');
            if (notes.length === 0 && !way.silent) fail('no note');
            if (tells(result.parsed.findings, pdf.SECRET)) fail('quoted');
        }
        if (shownIn(result, pdf.NEAR) !== 'shown') fail('the words beside it are lost');
    }
    assert.deepEqual(failures, []);
});

test('a note keeps the words that can be seen, and those of a word in part', async () => {
    const WHITE = '<w:color w:val="FFFFFF"/>';
    const SPACED = '<w:spacing w:val="40"/>';
    const quoted = async body => Array.from((await convertBody(body)).parsed.findings).find(({ code }) => code === 'characterSpacing').examples.join('|');
    assert.equal(await quoted(p(r('Tanık ', SPACED) + r('Perihan', SPACED + WHITE) + r(' dinlendi', SPACED))), 'Tanık dinlendi');
    // The same name where it can be read is no secret
    assert.equal(await quoted(p(r('Tanık ', SPACED) + r('Perihan', SPACED + WHITE)) + p(r('Perihan', SPACED))), 'Tanık Perihan|Perihan');
    // But words that each stand elsewhere can be told by what they say together
    assert.equal(await quoted(p(r('Borç', SPACED)) + p(r('ödendi', SPACED)) + p(r('Kira ', SPACED) + r('borç ödendi', SPACED + WHITE))), 'Borç|ödendi|Kira');
});

test('text condensed until its letters lie on each other is unseen, and condensed text that can be read isn\'t', async () => {
    const note = async rPr => Array.from((await convertBody(p(r('Metin ') + r('Perihan', rPr)))).parsed.findings, ({ code }) => code).includes('tinyText');
    assert.equal(await note('<w:spacing w:val="-200"/><w:sz w:val="24"/>'), true);
    assert.equal(await note('<w:spacing w:val="-30"/><w:sz w:val="24"/>'), false);
    assert.equal(await note('<w:w w:val="1"/>'), true);
    assert.equal(await note('<w:w w:val="66"/>'), false);
});

test('the reading over a word that is left out is quoted only if it can be seen', async () => {
    const guide = rPr => `<w:r><w:ruby><w:rubyPr/><w:rt>${r('Perihan', rPr)}</w:rt><w:rubyBase>${r('Temel')}</w:rubyBase></w:ruby></w:r>`;
    const quoted = async rPr => Array.from((await convertBody(p(guide(rPr)))).parsed.findings).find(({ code }) => code === 'phoneticGuides').examples[0];
    assert.equal(await quoted(''), 'Temel → Perihan');
    for (const rPr of ['<w:vanish/>', '<w:color w:val="FFFFFF"/>', '<w:sz w:val="2"/>']) assert.doesNotMatch(await quoted(rPr), /Perihan/, rPr);
});

const long = Array.from({ length: 12 }, (_, i) => p(r(`Davacı vekili ${i + 1} sayılı dilekçesini süresinde mahkemeye sunmuştur ve belgelerin incelenmesini istemiştir.`))).join('');
const paper = (width, height, more = '') => `<w:pgSz w:w="${width}" w:h="${height}"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>${more}`;
const section = sectPr => `<w:p><w:pPr><w:sectPr>${sectPr}</w:sectPr></w:pPr></w:p>`;
const PORTRAIT = paper(11906, 16838);
const LANDSCAPE = paper(16838, 11906);
const boxAt = (x, width, from = 'page') => p(r('Ek') + `<w:r><w:pict><v:shape style="position:absolute;margin-left:${x}pt;margin-top:100pt;width:${width}pt;height:40pt;` +
    `mso-position-horizontal-relative:${from};mso-position-vertical-relative:page" filled="f"><v:textbox><w:txbxContent>${p(r('Perihan'))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`);
const frameAt = x => p(r('Perihan'), `<w:framePr w:w="2400" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="${x}" w:y="2000"/>`);

test('what is off the page is told by the page of its own section', async () => {
    const isOff = async (body, sectPr) => Array.from((await convertBody(body, { sectPr })).parsed.findings, ({ code }) => code).includes('clippedText');
    for (const [name, off] of [['box', boxAt(640, 120)], ['frame', frameAt(12800)]]) {
        assert.equal(await isOff(long + section(PORTRAIT) + off + p(r('Son')), LANDSCAPE), false, `${name} on a landscape annex`);
        assert.equal(await isOff(long + section(LANDSCAPE) + off + p(r('Son')), PORTRAIT), true, `${name} on a portrait annex`);
        assert.equal(await isOff(off + long, PORTRAIT), true, `${name} on a portrait page`);
    }
});

test('a box to the left of a cell or column that may be at the right of the page isn\'t off it', async () => {
    const isOff = async (body, sectPr) => Array.from((await convertBody(body, { sectPr })).parsed.findings, ({ code }) => code).includes('clippedText');
    const inCell = inner => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${p(r('Sol'))}</w:tc><w:tc><w:tcPr/>${inner}</w:tc></w:tr></w:tbl>`;
    const near = boxAt(-250, 100, 'text');
    assert.equal(await isOff(long + inCell(near), PORTRAIT), false);
    assert.equal(await isOff(long + near, paper(11906, 16838, '<w:cols w:num="2"/>')), false);
    assert.equal(await isOff(long + near, PORTRAIT), true);
    assert.equal(await isOff(long + inCell(boxAt(-900, 100, 'text')), PORTRAIT), true);
});

test('a condensed line of dots or dashes keeps its size', async () => {
    for (const line of ['..............', '____________']) {
        const { xml } = await convertBody(p(r('İmza ') + r(line, '<w:spacing w:val="-120"/><w:sz w:val="24"/>')));
        assert.doesNotMatch(xml, /size="1"/, line);
    }
});

test('letters of a PDF that are narrow themselves aren\'t taken for a pile', async () => {
    const converted = async operators => {
        const page = new PdfPage();
        page.text(72, 100, 'Davacı vekili dilekçesini süresinde mahkemeye sunmuştur.');
        page.raw(`q ${operators}`).text(72, 130, 'Tanık Perihan dinlendi').raw('Q');
        return convertPdf(buildPdf([page]));
    };
    const narrow = await converted('12 Tz');
    assert.match(narrow.content, /Perihan/);
    assert.ok(!narrow.codes.includes('pdfTinyText'));
    const piled = await converted('-6 Tc');
    assert.doesNotMatch(piled.content, /Perihan/);
    assert.ok(piled.codes.includes('pdfTinyText'));
});

test('a page size and a word cut short are quoted by what they are', async () => {
    const page = new PdfPage({ size: [842, 1191] });
    page.text(72, 100, 'Davacı vekili dilekçesini süresinde mahkemeye sunmuştur.').text(72, 130, 'kat 297 daire', { size: 0.8 });
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(Array.from(parsed.findings.find(({ code }) => code === 'pdfPageSetup').examples), ['297 × 420 mm']);

    const { UnseenWords } = loadConverter();
    const words = new UnseenWords();
    words.read([{ text: 'Perihan Kaya', isSeen: false }]);
    words.read([{ text: 'Temel', isSeen: true }]);
    assert.equal(words.quote('Temel Peri\u2026 → Temel'), 'Temel \u2026 → Temel');
});

test('a remark or attached file a PDF hides is noted without its words', async () => {
    const noted = async flags => {
        const page = new PdfPage();
        page.text(72, 100, 'Davacı vekili dilekçesini süresinde mahkemeye sunmuştur.');
        page.annotate(`/Subtype /Text /F ${flags} /Rect [300 700 320 720] /Contents (Perihan)`);
        page.annotate(`/Subtype /FileAttachment /F ${flags} /Rect [300 600 320 620] /Contents (Perihan)`);
        return Array.from((await convertPdf(buildPdf([page]))).parsed.findings).filter(({ code }) => ['pdfComments', 'pdfAttachments'].includes(code));
    };
    assert.ok((await noted(2)).length > 0);
    for (const flags of [2, 32]) assert.ok(!tells(await noted(flags), 'Perihan'), `${flags}`);
    assert.ok(tells(await noted(4), 'Perihan'));
});
