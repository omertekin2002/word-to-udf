const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');
const { convert, assertOffsetsInBounds, assertTextInOrder, textOf, findingSummaries } = require('./helpers');
const { petitions } = require('./fixtures/petitions');

// The synthetic dava dilekçesi (tests/fixtures/petitions.js) saved by LibreOffice: same text, another
// producer's XML (see tests/fixtures/libreoffice/README.md)
const FIXTURE = path.join(__dirname, 'fixtures', 'libreoffice', 'dava-dilekcesi.docx');
const dava = petitions.find(petition => petition.name === 'dava dilekçesi');
const SYMBOL_FAMILY = /^(symbol|wingdings( 2)?)$/i;

let conversions;
const converted = () => conversions || (conversions = Promise.all([
    convert(fs.readFileSync(FIXTURE)),
    dava.build().then(convert)
]));

test('the LibreOffice fixture was saved by LibreOffice, with its check boxes as LibreOffice writes them', async () => {
    const zip = await JSZip.loadAsync(fs.readFileSync(FIXTURE));
    const app = await zip.file('docProps/app.xml').async('string');
    assert.match(app, /<Application>LibreOffice\//);
    // A w:sym whose run also names the symbol font (Word leaves the run's font alone)
    const document = await zip.file('word/document.xml').async('string');
    assert.match(document, /<w:rFonts[^>]*w:ascii="Wingdings"[^>]*\/><\/w:rPr><w:sym w:font="Wingdings" w:char="f0fe"\/>/);
});

test('the LibreOffice fixture converts to the same text as the Word-built dava dilekçesi', async () => {
    const [libreOffice, word] = await converted();
    assertOffsetsInBounds(libreOffice);
    assertTextInOrder(libreOffice.content, [...dava.texts, ...dava.footnotes.map((text, i) => `${i + 1}. ${text}`)]);
    assert.equal(libreOffice.content, word.content);
    assert.deepEqual(findingSummaries(libreOffice.parsed.findings).find(finding => finding.code === 'symbols'),
        findingSummaries(word.parsed.findings).find(finding => finding.code === 'symbols'));
});

test('the LibreOffice fixture\'s check boxes are written in the text font, and no content is in a symbol font', async () => {
    const [{ doc, content }] = await converted();
    const families = [...doc.querySelectorAll('content')].map(el => el.getAttribute('family')).filter(Boolean);
    assert.deepEqual(families.filter(family => SYMBOL_FAMILY.test(family)), []);
    const boxes = [...doc.querySelectorAll('elements content[startOffset]')].filter(el => /^[☑□]$/.test(textOf(el, content)));
    assert.deepEqual(boxes.map(el => [textOf(el, content), el.getAttribute('family')]),
        [['☑', 'Times New Roman'], ['☑', 'Times New Roman'], ['□', 'Times New Roman']]);
    for (const line of dava.checkBoxes) assert.ok(content.includes(line), line);
});
