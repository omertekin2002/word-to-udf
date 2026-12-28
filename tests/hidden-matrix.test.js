/**
 * What a reader can't see, however a document hides it and wherever it stands, is never made visible without a note, and
 * no note quotes it; what can be seen is written so, without a note that says otherwise. The ways and places are in
 * helpers/hidden-docx.js and helpers/hidden-pdf.js.
 */

const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody } = require('./helpers');
const { convertPdf } = require('./helpers/pdf');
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
