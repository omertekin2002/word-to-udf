/**
 * A header's or footer's picture behind the text that is as large as the page (a scanned letterhead)
 * or a picture watermark is the page's background: Word shows it behind the text of every page and
 * gives it no room, so it is written as <bgImage> with the margins it leaves, never in the header's
 * text. The page's canvas isn't there under Node, so a stand-in recolors and converts pictures.
 */
const { test } = require('node:test');
const assert = require('node:assert/strict');
const JSZip = require('jszip');
const { JSDOM } = require('jsdom');
const { loadConverter, buildDocx, findingSummaries } = require('./helpers');

const { DOMParser } = new JSDOM('').window;
const PNG = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x01]);
const GIF = Buffer.from('GIF89a\x01', 'latin1');
const EMU = 12700;

const p = runs => `<w:p>${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const BODY = p(r('Dilekçe metni'));
const PAGE = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>';

/** An anchored picture: where, its size in points, and what else its anchor and a:blip hold */
const anchored = ({ h = '<wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>',
    v = '<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>',
    size = [595.3, 841.9], behind = '1', wrap = '<wp:wrapNone/>', blip = '', rId = 'rIdPage' } = {}) =>
    `<w:r><w:drawing><wp:anchor behindDoc="${behind}">${h}${v}<wp:extent cx="${Math.round(size[0] * EMU)}" cy="${Math.round(size[1] * EMU)}"/>${wrap}` +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    `<pic:pic><pic:blipFill><a:blip r:embed="${rId}">${blip}</a:blip></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
const at = (axis, relativeFrom, inner) => `<wp:position${axis} relativeFrom="${relativeFrom}">${inner}</wp:position${axis}>`;
const offset = points => `<wp:posOffset>${Math.round(points * EMU)}</wp:posOffset>`;
const align = value => `<wp:align>${value}</wp:align>`;
const watermark = ({ style = 'width:300pt;height:200pt;mso-position-horizontal:center;mso-position-horizontal-relative:margin;' +
    'mso-position-vertical:center;mso-position-vertical-relative:margin', fade = '' } = {}) =>
    `<w:r><w:pict><v:shape id="WordPictureWatermark1" style="position:absolute;${style};z-index:-251657216"><v:imagedata r:id="rIdPage"${fade}/></v:shape></w:pict></w:r>`;
const WASHOUT = ' gain="19661f" blacklevel="22938f"';

/** Convert BODY with these parts: [kind, type, inner] of each header and footer */
async function convertWith(parts, { body = BODY, sectPr = '', cropImage, drawText, picture = PNG } = {}) {
    const { DocxParser, UdfGenerator } = loadConverter();
    const parser = new DocxParser();
    if (cropImage) parser.cropImage = cropImage;
    if (drawText) parser.drawText = drawText;
    const docx = await buildDocx(body, {
        sectPr: parts.map(([kind, type], i) => `<w:${kind}Reference w:type="${type}" r:id="rIdPart${i}"/>`).join('') + PAGE + sectPr,
        parts: parts.map(([kind, , inner], i) => ({ name: `${kind}${i}.xml`, root: kind === 'header' ? 'hdr' : 'ftr', type: kind, id: `rIdPart${i}`,
            inner, rels: { rIdPage: 'media/page.png', rIdOther: 'media/other.png' } })),
        files: { 'word/media/page.png': picture, 'word/media/other.png': Buffer.concat([PNG, Buffer.from([2])]) }
    });
    const parsed = await parser.parse(docx);
    const blob = await new UdfGenerator().generate(parsed);
    const xml = await (await JSZip.loadAsync(await blob.arrayBuffer())).file('content.xml').async('string');
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    const element = doc.querySelector('properties > bgImage');
    return {
        doc, xml, findings: findingSummaries(parsed.findings).map(({ code }) => code),
        data: element && element.getAttribute('bgImageData'),
        margins: element && ['Left', 'Up', 'Rigt', 'Bottom'].map(side => Math.round(Number(element.getAttribute(`bgImage${side}Margin`))))
    };
}

/** A stand-in for the canvas: keeps what it was asked for */
function fakeCanvas() {
    const calls = [];
    return { calls, cropImage: async (bytes, format, crop, turn, color) => {
        calls.push({ format, crop, color });
        return Buffer.concat([PNG, Buffer.from([9])]);
    } };
}

test('a page-sized picture behind the text in the header is the page\'s background, not a picture in the header', async () => {
    const { doc, xml, data, margins, findings } = await convertWith([['header', 'default', p(anchored() + r('Antet'))]]);
    assert.equal(data, PNG.toString('base64'));
    assert.deepEqual(margins, [0, 0, 0, 0]);
    assert.equal(doc.querySelectorAll('image').length, 0);
    assert.equal(doc.querySelector('header').textContent, '');
    assert.deepEqual(findings, []);
    assert.match(xml, /<pageFormat [^>]*\/><bgImage bgImageSource="" bgImageData="[^"]+" bgImageBottomMargin="[\d.]+" bgImageUpMargin="[\d.]+" bgImageRigtMargin="[\d.]+" bgImageLeftMargin="[\d.]+" \/><\/properties>/);
});

test('a header with nothing but the background writes no <header>', async () => {
    const { doc, margins } = await convertWith([['header', 'default', p(anchored())]]);
    assert.equal(doc.querySelectorAll('header').length, 0);
    assert.deepEqual(margins, [0, 0, 0, 0]);
});

test('its margins come from its place: by the page, the margins, a column or an alignment', async () => {
    const size = [400, 500];
    for (const [h, v, expected] of [
        [at('H', 'page', offset(50)), at('V', 'page', offset(100)), [50, 100, 145, 242]],
        [at('H', 'margin', offset(10)), at('V', 'margin', offset(20)), [82, 92, 113, 250]],
        [at('H', 'column', offset(-72)), at('V', 'paragraph', offset(0)), [0, 36, 195, 306]],
        [at('H', 'page', align('center')), at('V', 'page', align('bottom')), [98, 342, 98, 0]],
        [at('H', 'margin', align('right')), at('V', 'margin', align('center')), [123, 171, 72, 171]]
    ]) {
        const { margins } = await convertWith([['header', 'default', p(anchored({ h, v, size }))]]);
        assert.deepEqual(margins, expected, h + v);
    }
});

test('a page of another size than A4 keeps the picture\'s share of it', async () => {
    const letter = PAGE.replace('w:w="11906" w:h="16838"', 'w:w="12240" w:h="15840"');
    const { DocxParser } = loadConverter();
    const docx = await buildDocx(BODY, { sectPr: '<w:headerReference w:type="default" r:id="rIdH"/>' + letter,
        parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdH', inner: p(anchored({ size: [612, 792] })), rels: { rIdPage: 'media/page.png' } }],
        files: { 'word/media/page.png': PNG } });
    const { pageBackground } = await new DocxParser().parse(docx);
    assert.deepEqual([pageBackground.left, pageBackground.top, pageBackground.right, pageBackground.bottom], [0, 0, 0, 0]);
});

test('Word\'s picture watermark is the background whatever its size, faded as Word shows it', async () => {
    const { calls, cropImage } = fakeCanvas();
    const { data, margins, findings } = await convertWith([['header', 'default', p(watermark({ fade: WASHOUT }))]], { cropImage });
    assert.deepEqual(margins, [148, 321, 148, 321]);
    assert.notEqual(data, PNG.toString('base64'));
    assert.equal(calls.length, 1);
    assert.equal(calls[0].color.color, 'linear');
    assert.ok(Math.abs(calls[0].color.gain - 0.3) < 0.001 && Math.abs(calls[0].color.offset - 0.7) < 0.001);
    assert.deepEqual(findings, []);
});

test('DrawingML\'s washout and transparency are the same fade', async () => {
    for (const [blip, gain, shift] of [['<a:lum bright="70000" contrast="-70000"/>', 0.3, 0.7], ['<a:alphaModFix amt="20000"/>', 0.2, 0.8]]) {
        const { calls, cropImage } = fakeCanvas();
        await convertWith([['header', 'default', p(anchored({ blip }))]], { cropImage });
        assert.ok(Math.abs(calls[0].color.gain - gain) < 0.001 && Math.abs(calls[0].color.offset - shift) < 0.001, blip);
    }
});

test('a fade sets every color value but not the transparency', () => {
    const { recolorPixels } = loadConverter();
    const pixels = Uint8ClampedArray.from([0, 255, 100, 40]);
    recolorPixels(pixels, { color: 'linear', gain: 0.2, offset: 0.8 });
    assert.deepEqual([...pixels], [204, 255, 224, 40]);
});

test('a picture that can\'t be faded is left out and noted, as the text over it couldn\'t be read', async () => {
    const parts = [['header', 'default', p(watermark({ fade: WASHOUT }))]];
    for (const cropImage of [undefined, async () => { throw new Error('no canvas'); }]) {
        const { doc, data, findings } = await convertWith(parts, { cropImage });
        assert.equal(data, null);
        assert.equal(doc.querySelectorAll('image').length, 0);
        assert.ok(findings.includes('headersFooters'));
    }
});

test('a GIF is the background as PNG, and is left out and noted when it can\'t be converted', async () => {
    const parts = [['header', 'default', p(anchored())]];
    const { cropImage } = fakeCanvas();
    assert.ok((await convertWith(parts, { cropImage, picture: GIF })).data.startsWith(PNG.subarray(0, 6).toString('base64')));
    const without = await convertWith(parts, { picture: GIF });
    assert.equal(without.data, null);
    assert.ok(without.findings.includes('headersFooters'));
});

test('a picture reaching past the page is cut at its edges', async () => {
    const { calls, cropImage } = fakeCanvas();
    const { margins } = await convertWith([['header', 'default', p(anchored({ h: at('H', 'page', offset(-59.53)), size: [714.36, 841.9] }))]], { cropImage });
    assert.deepEqual(margins, [0, 0, 0, 0]);
    assert.ok(Math.abs(calls[0].crop.left - 1 / 12) < 0.001 && Math.abs(calls[0].crop.right - 1 / 12) < 0.001);
});

test('a small logo behind the text, and a large picture text wraps around or in line with it, stay in the header', async () => {
    for (const run of [anchored({ size: [120, 60] }), anchored({ size: [450, 500], behind: '0', wrap: '<wp:wrapTopAndBottom/>' }),
        anchored({ size: [425, 425] }).replace(/<wp:anchor[^>]*>/, '<wp:inline>').replace('</wp:anchor>', '</wp:inline>')]) {
        const { doc, data } = await convertWith([['header', 'default', p(run)]]);
        assert.equal(data, null);
        assert.equal(doc.querySelectorAll('header image').length, 1);
    }
});

test('a tall strip at the page\'s edge, and a picture in front of the text, are backgrounds too', async () => {
    const strip = await convertWith([['footer', 'default', p(anchored({ size: [60, 700] }) + r('Alt bilgi'))]]);
    assert.deepEqual(strip.margins, [0, 0, 535, 142]);
    assert.equal(strip.doc.querySelectorAll('footer').length, 1);
    assert.deepEqual((await convertWith([['header', 'default', p(anchored({ behind: '0' }))]])).margins, [0, 0, 0, 0]);
});

test('the largest of several is written and the others are noted; one in several headers is one', async () => {
    const small = watermark();
    const { data, findings } = await convertWith([['header', 'default', p(small)], ['footer', 'default', p(anchored({ rId: 'rIdOther' }))]]);
    assert.ok(data.length > PNG.toString('base64').length - 1);
    assert.deepEqual(findings, ['headersFooters']);

    const every = [['header', 'default', p(small)], ['header', 'first', p(small)], ['header', 'even', p(small)]];
    assert.deepEqual((await convertWith(every, { sectPr: '<w:titlePg/>' })).findings, []);
    const withText = [['header', 'default', p(small)], ['header', 'first', p(small + r('AV. AD SOYAD'))]];
    const first = await convertWith(withText, { sectPr: '<w:titlePg/>' });
    assert.equal(first.doc.querySelectorAll('bgImage').length, 1);
    assert.ok(first.xml.includes('AV. AD SOYAD'));
    assert.ok(!first.findings.includes('headersFooters'));
});

test('a first page\'s own letterhead picture is the background, with the note that every page shows it', async () => {
    const { margins, findings, doc } = await convertWith([['header', 'first', p(anchored())]], { sectPr: '<w:titlePg/>' });
    assert.deepEqual(margins, [0, 0, 0, 0]);
    assert.deepEqual(findings, ['headerFooterOnEveryPage']);
    assert.equal(doc.querySelectorAll('image').length, 0);
});

const textWatermark = (text, { style = 'width:400pt;height:100pt;rotation:315;mso-position-horizontal:center;mso-position-horizontal-relative:margin;' +
    'mso-position-vertical:center;mso-position-vertical-relative:margin', fill = '<v:fill opacity=".5"/>' } = {}) =>
    `<w:r><w:pict><v:shape id="PowerPlusWaterMarkObject1" style="position:absolute;${style}" fillcolor="silver" stroked="f">${fill}` +
    `<v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt;font-weight:bold" string="${text}"/></v:shape></w:pict></w:r>`;

test('a text watermark is drawn as the page\'s background, turned and faded, and never written as text', async () => {
    const calls = [];
    const drawText = async drawing => { calls.push(drawing); return PNG; };
    const every = ['default', 'first', 'even'].map(type => ['header', type, p(textWatermark('TASLAK'))]);
    const { data, margins, xml, findings } = await convertWith(every, { drawText, sectPr: '<w:titlePg/>' });
    assert.equal(data, PNG.toString('base64'));
    // The box around 400 × 100 pt turned by 45 degrees, in the middle of the page
    assert.deepEqual(margins, [121, 244, 121, 244]);
    assert.equal(calls.length, 1, 'drawn once for the three headers');
    const { text, rotation, font, bold, italic, color, opacity, canvas, centre } = calls[0];
    assert.deepEqual([text, rotation, font, bold, italic, color, opacity], ['TASLAK', 315, 'Calibri', true, false, '#C0C0C0', 0.5]);
    assert.ok(Math.abs(centre.x - canvas.width / 2) < 0.01 && Math.abs(centre.y - canvas.height / 2) < 0.01);
    assert.ok(!xml.includes('TASLAK'));
    assert.deepEqual(findings, []);
});

test('a text watermark reaching past the page is drawn where it is on the page', async () => {
    const calls = [];
    const { margins } = await convertWith([['header', 'default', p(textWatermark('TASLAK', { style: 'width:400pt;height:100pt;margin-left:-172pt;' +
        'mso-position-horizontal-relative:margin;mso-position-vertical-relative:margin' }))]], { drawText: async drawing => { calls.push(drawing); return PNG; } });
    assert.deepEqual(margins, [0, 72, 295, 670]);
    assert.deepEqual([calls[0].canvas.width, calls[0].centre.x], [300, 100]);
});

test('a text watermark that can\'t be drawn, or another one\'s words, are left out with the note', async () => {
    const warn = console.warn;
    console.warn = () => {};
    try {
        for (const drawText of [undefined, async () => { throw new Error('no canvas'); }]) {
            const { data, findings } = await convertWith([['header', 'default', p(textWatermark('TASLAK'))]], { drawText });
            assert.equal(data, null);
            assert.deepEqual(findings, ['headersFooters']);
        }
    } finally {
        console.warn = warn;
    }
    const other = await convertWith([['header', 'default', p(textWatermark('TASLAK'))], ['header', 'first', p(textWatermark('GİZLİDİR'))]],
        { drawText: async () => PNG, sectPr: '<w:titlePg/>' });
    assert.ok(other.data);
    assert.deepEqual(other.findings, ['headersFooters']);
});

test('a page-sized picture behind the body\'s text shows on one page only: it stays in the text, no larger than the text area', async () => {
    const { DocxParser } = loadConverter();
    const docx = await buildDocx(p(anchored({ rId: 'rId_image1' }) + r('Kapak')), { sectPr: PAGE, media: { 'image1.png': PNG } });
    const parsed = await new DocxParser().parse(docx);
    assert.equal(parsed.pageBackground, null);
    const { width, height } = parsed.elements[0].runs.find(run => run.type === 'image');
    assert.ok(width <= 451.3 && height <= 697.9 && Math.abs(width / height - 595.3 / 841.9) < 0.01, `${width} × ${height}`);
    assert.deepEqual(findingSummaries(parsed.findings).map(({ code }) => code), ['floatingImages']);
});

test('a background counts toward the size limit of the output', async () => {
    const { DocxParser, UdfGenerator } = loadConverter();
    const docx = await buildDocx(BODY, { sectPr: '<w:headerReference w:type="default" r:id="rIdH"/>' + PAGE,
        parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdH', inner: p(anchored()), rels: { rIdPage: 'media/page.png' } }],
        files: { 'word/media/page.png': Buffer.concat([PNG, Buffer.alloc(20000)]) } });
    const generator = new UdfGenerator();
    generator.maxXmlLength = 10000;
    await assert.rejects(async () => generator.generate(await new DocxParser().parse(docx)), { code: 'tooLarge' });
});
