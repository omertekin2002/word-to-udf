const { test } = require('node:test');
const assert = require('node:assert/strict');
const { loadConverter, buildDocx } = require('./helpers');

// A long table or a long paragraph converts in time that grows with its length, not with its
// square. Conversion runs on the page's main thread, so a quadratic step froze the tab for many
// seconds on a table of a few thousand rows (an account statement or a debt schedule annexed to a
// petition) or a paragraph of a few thousand runs.

const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const cell = text => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${r(text)}</w:p></w:tc>`;
/** A three-column table of `rows` rows, one run in each cell */
const table = rows => '<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
    Array.from({ length: rows }, (_, i) => `<w:tr>${cell(`A${i}`)}${cell(`B${i}`)}${cell(String(i * 7))}</w:tr>`).join('') +
    '</w:tbl><w:p/>';
/** One paragraph of `runs` runs, bold and plain in turn */
const paragraph = runs => '<w:p>' +
    Array.from({ length: runs }, (_, i) => (i % 2 ? r(`düz ${i} `) : r(`kalın ${i} `, '<w:b/>'))).join('') + '</w:p>';

/** One paragraph with a group of `shapes` lines, all hidden in Word's Selection Pane */
const hiddenShapes = shapes => '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><a:graphic>' +
    '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><wpg:wgp xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">' +
    '<wps:wsp><wps:cNvPr id="2" name="Çizgi" hidden="1"/><wps:spPr/></wps:wsp>'.repeat(shapes) +
    '</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';

const fldChar = type => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const dateField = '<w:p>' + fldChar('begin') + '<w:r><w:instrText xml:space="preserve"> DATE </w:instrText></w:r>' +
    fldChar('separate') + r('01.12.2026') + fldChar('end') + '</w:p>';

/**
 * Parse a document and count the calls to DocxParser#parseRunFormatting, the per-run formatting work,
 * made while the fields of a part are worked out (findPartFields)
 * @param {string} bodyXml
 * @returns {Promise<{parsed: Object, calls: number}>}
 */
async function countFieldPassFormatting(bodyXml) {
    const { DocxParser } = loadConverter();
    const { parseRunFormatting, findPartFields } = DocxParser.prototype;
    let inFieldPass = false;
    let calls = 0;
    DocxParser.prototype.findPartFields = function (...args) {
        inFieldPass = true;
        try {
            return findPartFields.apply(this, args);
        } finally {
            inFieldPass = false;
        }
    };
    DocxParser.prototype.parseRunFormatting = function (...args) {
        if (inFieldPass) calls++;
        return parseRunFormatting.apply(this, args);
    };
    const parsed = await new DocxParser().parse(await buildDocx(bodyXml));
    return { parsed, calls };
}

test('the field pass works out no run formatting for a field-free long table and long paragraph', async () => {
    // It used to work out every run's formatting again, through the run's paragraph style and table,
    // whose w:pPr and w:tblPr were looked up by listing all the paragraph's runs or the table's rows
    const { calls } = await countFieldPassFormatting(table(200) + paragraph(400));
    assert.equal(calls, 0);
});

test('a field after a long paragraph still has its result worked out and reported, and only its result', async () => {
    const { parsed, calls } = await countFieldPassFormatting(paragraph(400) + dateField);
    const finding = JSON.parse(JSON.stringify(parsed.findings)).find(f => f.code === 'fieldResults');
    assert.ok(finding, 'the DATE field is reported');
    assert.deepEqual(finding.occurrences.map(o => o.example), ['DATE → 01.12.2026']);
    // The result run and the field character after it, which close the result; none of the paragraph's runs
    assert.ok(calls >= 1 && calls <= 2, `${calls} calls`);
});

/**
 * Seconds to parse and generate a document, the better of two runs to damp a stray pause
 * @param {Buffer} docx
 * @returns {Promise<number>}
 */
async function conversionTime(docx) {
    const { DocxParser, UdfGenerator } = loadConverter();
    let best = Infinity;
    for (let i = 0; i < 2; i++) {
        const start = performance.now();
        await new UdfGenerator().generate(await new DocxParser().parse(docx));
        best = Math.min(best, performance.now() - start);
    }
    return best;
}

test('conversion time grows about linearly with a table\'s rows, a paragraph\'s runs and a group\'s hidden shapes', async () => {
    // The ratio of two sizes doesn't depend on the machine's speed: four times the length takes at
    // most about 4 times as long when the work is linear (about 3 here, as fixed costs weigh more in
    // the smaller one), and toward 16 times when it is quadratic (9 for the table when this test was
    // written). 6 leaves room for noise and still catches a quadratic step. Warm up first so the
    // smaller document doesn't pay for compiling the converter.
    await conversionTime(await buildDocx(table(100) + paragraph(200)));
    const cases = [
        ['table rows', table(400), table(1600)],
        ['paragraph runs', paragraph(1000), paragraph(4000)],
        ['hidden shapes of a group', hiddenShapes(1500), hiddenShapes(6000)]
    ];
    for (const [what, small, large] of cases) {
        const smallTime = await conversionTime(await buildDocx(small));
        const largeTime = await conversionTime(await buildDocx(large));
        const ratio = largeTime / smallTime;
        assert.ok(ratio < 6, `four times the ${what} took ${ratio.toFixed(1)} times as long ` +
            `(${smallTime.toFixed(0)} ms, then ${largeTime.toFixed(0)} ms)`);
    }
});

test('a finding\'s place is the nearest text, the one before when as near, found without reading the document again for each', async () => {
    const { DocxParser } = loadConverter();
    const text = value => `<w:p><w:r><w:t>${value}</w:t></w:r></w:p>`;
    const missing = '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        '<pic:pic><pic:blipFill><a:blip r:embed="rIdYok"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
    const parsed = await new DocxParser().parse(await buildDocx(
        missing + text('Bir') + text('İki') + missing.repeat(3) + text('Üç') + missing));
    assert.deepEqual(JSON.parse(JSON.stringify(parsed.findings))[0].occurrences.map(({ example }) => example), ['Bir', 'İki', 'İki', 'Üç', 'Üç']);

    let calls = 0;
    const { paragraphRuns } = DocxParser.prototype;
    DocxParser.prototype.paragraphRuns = function (...args) {
        calls++;
        return paragraphRuns.apply(this, args);
    };
    const count = async pictures => {
        calls = 0;
        await new DocxParser().parse(await buildDocx(text('Bir') + missing.repeat(pictures)));
        return calls;
    };
    const [few, many] = [await count(50), await count(200)];
    assert.ok(many < few * 5, `${few} calls for 50 pictures, ${many} for 200`);
});
