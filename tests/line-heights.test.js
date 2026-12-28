const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

// A line height set in points (Exactly, At least) is written as the multiple of single spacing that
// gives the paragraph's text that height, and reported only when it changes the lines

const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const height = (points, rule) => `<w:spacing w:line="${points * 20}" w:lineRule="${rule}"/>`;
const p = (runs, points, rule, more = '') => `<w:p><w:pPr>${height(points, rule)}${more}</w:pPr>${runs}</w:p>`;
// The first bytes of a PNG file, all the parser reads
const PNG = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
const size = points => `<w:sz w:val="${points * 2}"/>`;
const font = name => `<w:rFonts w:ascii="${name}" w:hAnsi="${name}"/>`;

/** The paragraphs of the body, as [LineSpacing, size of the first content] */
const written = ({ doc }) => [...doc.querySelectorAll('elements > paragraph')].map(para =>
    [Number(para.getAttribute('LineSpacing') || 0), Number(para.querySelector('content').getAttribute('size'))]);

test('an exact or at-least height is the multiple of the largest text\'s single line', async () => {
    const result = await convertBody(
        p(r('Tam'), 18, 'exact') + p(r('En az'), 24, 'atLeast') +
        p(r('Calibri', font('Calibri') + size(11)), 20, 'exact') +
        p(r('Küçük ') + r('ve büyük', size(16)), 27.6, 'exact'));

    // 13.8 pt for 12 pt text; Calibri 11 is 13.42 pt high, 16 pt text 18.4
    assert.deepEqual(written(result).map(([spacing]) => spacing), [0.3, 0.74, 0.49, 0.5]);
    assert.deepEqual(findingSummaries(result.parsed.findings).map(({ code, count }) => [code, count]), [['lineSpacing', 4]]);
});

test('a height the text has anyway is single spacing without a note; tighter lines are single with one', async () => {
    const same = await convertBody(p(r('En az 12'), 12, 'atLeast') + p(r('En az 0'), 0, 'atLeast') +
        p(r('Tam tek'), 13.8, 'exact') + p(r('Büyük', size(20)), 12, 'atLeast'));
    assert.deepEqual(written(same).map(([spacing]) => spacing), [0, 0, 0, 0]);
    assert.deepEqual(findingSummaries(same.parsed.findings), []);

    const tighter = await convertBody(p(r('Sıkı'), 10, 'exact'));
    assert.deepEqual(written(tighter), [[0, 12]]);
    assert.deepEqual(findingSummaries(tighter.parsed.findings), [{ code: 'lineSpacing', count: 1, examples: ['Sıkı'] }]);

    // Word raises only the lines of small letters, which a multiple can't tell apart
    const mixed = await convertBody(p(r('Küçük ', size(8)) + r('büyük', size(20)), 16, 'atLeast'));
    assert.deepEqual(written(mixed)[0][0], 0);
    assert.deepEqual(findingSummaries(mixed.parsed.findings).map(({ code }) => code), ['lineSpacing']);
});

test('an empty spacer paragraph keeps its height, by its letters\' size when it is under a line', async () => {
    const result = await convertBody(p('', 2, 'exact') + p('', 24, 'exact') + p('', 24, 'atLeast') + p('', 2, 'atLeast') +
        p(r('  '), 5, 'exact') + p(r('Metin'), 13.8, 'exact') +
        // An underlined blank is a line to write on
        p(r('    ', '<w:u w:val="single"/>'), 5, 'exact'));

    assert.deepEqual(written(result), [[0, 2], [0.74, 12], [0.74, 12], [0, 12], [0, 4], [0, 12], [0, 12]]);
    assert.deepEqual(findingSummaries(result.parsed.findings).map(({ code, count }) => [code, count]), [['lineSpacing', 1]]);
});

test('an empty list item is a line with a marker, not a spacer', async () => {
    const result = await convertBody(p('', 2, 'exact', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'), {
        numbering: '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
            '<w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
    });
    assert.deepEqual(written(result), [[0, 12]]);
});

test('a paragraph with a picture is single-spaced', async () => {
    const picture = '<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        '<pic:pic><pic:blipFill><a:blip r:embed="rId_image1"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const result = await convertBody(p(r('Logo ') + picture, 24, 'atLeast'), { media: { 'image1.png': PNG } });
    assert.deepEqual(written(result), [[0, 12]]);
    assert.ok(findingSummaries(result.parsed.findings).some(({ code }) => code === 'lineSpacing'));
});

test('a paragraph joined to the next one gets the height for the whole text', async () => {
    const hidden = '<w:rPr><w:vanish/><w:specVanish/></w:rPr>';
    const result = await convertBody(p(r('Başlık:'), 27.6, 'exact', hidden) + `<w:p>${r(' metin', size(16))}</w:p>`);
    const el = [...result.doc.querySelectorAll('content[startOffset]')].find(item => textOf(item, result.content) === 'Başlık:');
    assert.equal(el.closest('paragraph').getAttribute('LineSpacing'), '0.5');
    assert.deepEqual(findingSummaries(result.parsed.findings).find(({ code }) => code === 'lineSpacing').examples, ['Başlık: metin']);
});

test('a picture much higher than its exactly spaced line, which Word cuts down to a strip, is written whole and reported', async () => {
    const graphic = '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        '<pic:pic><pic:blipFill><a:blip r:embed="rId_image1"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>';
    const extent = height => `<wp:extent cx="914400" cy="${height * 12700}"/>`;
    const inline = height => `<w:r><w:drawing><wp:inline>${extent(height)}${graphic}</wp:inline></w:drawing></w:r>`;
    const anchored = height => `<w:r><w:drawing><wp:anchor behindDoc="0">${extent(height)}<wp:wrapSquare/>${graphic}</wp:anchor></w:drawing></w:r>`;
    const media = { media: { 'image1.png': PNG } };
    const clipped = async (body, options = {}) => {
        const { doc, parsed } = await convertBody(body, { ...media, ...options });
        assert.equal(doc.querySelectorAll('image').length, 1);
        const found = JSON.parse(JSON.stringify(parsed.findings)).find(({ code }) => code === 'clippedText');
        return found ? found.occurrences : [];
    };

    // Exactly 12 pt
    assert.deepEqual(await clipped(p(r('Kaşe ') + inline(90), 12, 'exact')), [{ example: '', location: { kind: 'paragraph', paragraph: 1 } }]);
    // High enough a line, one that grows, a picture hardly higher than its line, and one that isn't on the line
    assert.deepEqual(await clipped(p(r('Kaşe ') + inline(90), 90, 'exact')), []);
    assert.deepEqual(await clipped(p(r('Kaşe ') + inline(90), 12, 'atLeast')), []);
    assert.deepEqual(await clipped(p(r('Kaşe ') + inline(14.5), 12, 'exact')), []);
    assert.deepEqual(await clipped(p(r('Kaşe ') + anchored(90), 12, 'exact')), []);

    // In a footnote too
    const note = { footnotes: { 1: p(inline(90), 12, 'exact') }, footnoteRels: { rId_image1: 'media/image1.png' } };
    assert.equal((await clipped(p(r('Metin') + '<w:r><w:footnoteReference w:id="1"/></w:r>', 12, 'auto'), note)).length, 1);

    // Once where the row that holds it cuts off text as well
    const row = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="300" w:hRule="exact"/></w:trPr><w:tc>` +
        `${p(r('Bir ') + inline(90) + '<w:r><w:br/></w:r>' + r('İki') + '<w:r><w:br/></w:r>' + r('Üç'), 12, 'exact')}</w:tc></w:tr></w:tbl>${p(r('Son'), 12, 'auto')}`;
    assert.equal((await clipped(row)).length, 1);
});
