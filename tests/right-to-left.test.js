const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

// In a right-to-left paragraph (w:bidi) Word reads w:jc's and w:ind's left and right as the start and
// end of its lines, so they are the other way round on the page

const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (text, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr>${r(text)}</w:p>`;
const jc = val => `<w:jc w:val="${val}"/>`;
const BIDI = '<w:bidi/>';
const style = (id, pPr, basedOn) => `<w:style w:type="paragraph" w:styleId="${id}">` +
    (basedOn ? `<w:basedOn w:val="${basedOn}"/>` : '') + `<w:pPr>${pPr}</w:pPr></w:style>`;

/** Alignment, LeftIndent, RightIndent and FirstLineIndent of the paragraph holding this text */
function layoutOf({ doc, content }, text) {
    const el = [...doc.querySelectorAll('elements content[startOffset]')].find(item => textOf(item, content).includes(text));
    return ['Alignment', 'LeftIndent', 'RightIndent', 'FirstLineIndent'].map(name => Number(el.closest('paragraph').getAttribute(name) || 0));
}

test('alignment follows the direction: start is at the right, end at the left', async () => {
    const cases = [['', 2], [jc('left'), 2], [jc('start'), 2], [jc('right'), 0], [jc('end'), 0], [jc('center'), 1], [jc('both'), 3],
        [jc('lowKashida'), 3], [jc('mediumKashida'), 3], [jc('highKashida'), 3]];
    const result = await convertBody(cases.map(([pPr], i) => p(`نص ${i}`, BIDI + pPr)).join(''));

    cases.forEach(([pPr, alignment], i) => assert.equal(layoutOf(result, `نص ${i}`)[0], alignment, pPr));
    assert.deepEqual(findingSummaries(result.parsed.findings).map(({ code, count }) => [code, count]), [['rightToLeft', cases.length]]);
});

test('the side indents change sides, and a first-line or hanging indent is left out', async () => {
    const result = await convertBody(
        p('نص أول', `${BIDI}<w:ind w:left="1440" w:right="360"/>`) +
        p('نص ثان', `${BIDI}<w:ind w:left="720" w:hanging="720"/>`) +
        p('نص ثالث', `${BIDI}<w:ind w:firstLine="708"/>`) +
        p('نص رابع', `${BIDI}<w:ind w:left="-567"/>`));

    assert.deepEqual(layoutOf(result, 'نص أول'), [2, 18, 72, 0]);
    assert.deepEqual(layoutOf(result, 'نص ثان'), [2, 0, 36, 0]);
    assert.deepEqual(layoutOf(result, 'نص ثالث'), [2, 0, 0, 0]);
    assert.deepEqual(layoutOf(result, 'نص رابع'), [2, 0, 0, 0]);
});

test('the direction is resolved through the styles, and w:val="0" turns it off', async () => {
    const result = await convertBody(
        p('Stilden', '<w:pStyle w:val="Alt"/>') +
        p('Kapalı', '<w:pStyle w:val="Alt"/><w:bidi w:val="0"/>') +
        p('Düz', '<w:bidi w:val="0"/><w:ind w:left="720" w:hanging="360"/>'), {
            styles: style('Arapca', `${BIDI}<w:ind w:left="720"/>`) + style('Alt', jc('left'), 'Arapca')
        });

    assert.deepEqual(layoutOf(result, 'Stilden'), [2, 0, 36, 0]);
    assert.deepEqual(layoutOf(result, 'Kapalı'), [0, 36, 0, 0]);
    assert.deepEqual(layoutOf(result, 'Düz'), [0, 36, 0, -18]);
    assert.deepEqual(findingSummaries(result.parsed.findings), [{ code: 'rightToLeft', count: 1, examples: ['Stilden'] }]);
});

test('it holds in a table cell, the header, a footnote and a list item numbered in text', async () => {
    const pPr = `${BIDI}<w:ind w:left="720"/>`;
    const result = await convertBody(
        `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${p('خلية', pPr)}</w:tc></w:tr></w:tbl>` +
        p('بند', '<w:bidi/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') +
        `<w:p>${r('Not')}<w:r><w:footnoteReference w:id="1"/></w:r></w:p>`, {
            sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
            parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p('رأس', pPr) }],
            footnotes: { 1: p('حاشية', pPr) },
            numbering: '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
                '<w:lvlText w:val="Madde %1:"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' +
                '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
        });

    for (const text of ['خلية', 'رأس', 'حاشية', 'بند']) assert.deepEqual(layoutOf(result, text), [2, 0, 36, 0], text);
    // A right-aligned item's marker is followed by a space: a tab would have no stop to reach
    assert.ok(result.content.includes('Madde 1: بند'));
    assert.equal(findingSummaries(result.parsed.findings).find(({ code }) => code === 'rightToLeft').count, 4);
});
