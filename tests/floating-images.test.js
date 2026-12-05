const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, findingSummaries } = require('./helpers');

const p = inner => `<w:p>${inner}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const tbl = rows => '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
    rows.map(cells => `<w:tr>${cells.map(inner => `<w:tc>${inner}</w:tc>`).join('')}</w:tr>`).join('') + '</w:tbl>';

const PIC_GRAPHIC = rId => '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    `<pic:pic><pic:blipFill><a:blip r:embed="${rId}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>`;
/** The contents of a DrawingML picture, 1 in by 0.5 in (72 by 36 points), inline */
const inlineDrawing = (rId = 'rId_image1') =>
    `<w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/>${PIC_GRAPHIC(rId)}</wp:inline></w:drawing>`;
/** The same picture floating: anchored to the page with the given wrap and layering */
const anchoredDrawing = (rId = 'rId_image1', { wrap = '<wp:wrapSquare wrapText="bothSides"/>', behindDoc = '0' } = {}) =>
    `<w:drawing><wp:anchor simplePos="0" relativeHeight="251659264" behindDoc="${behindDoc}" locked="0" layoutInCell="1" allowOverlap="1">` +
    '<wp:simplePos x="0" y="0"/>' +
    '<wp:positionH relativeFrom="page"><wp:posOffset>5029200</wp:posOffset></wp:positionH>' +
    '<wp:positionV relativeFrom="page"><wp:posOffset>457200</wp:posOffset></wp:positionV>' +
    `<wp:extent cx="914400" cy="457200"/>${wrap}${PIC_GRAPHIC(rId)}</wp:anchor></w:drawing>`;
const run = inner => `<w:r>${inner}</w:r>`;
const inlinePicture = (rId) => run(inlineDrawing(rId));
const anchoredPicture = (rId, options) => run(anchoredDrawing(rId, options));
const behindText = rId => anchoredPicture(rId, { wrap: '<wp:wrapNone/>', behindDoc: '1' });

/** A VML picture, 120 by 40 points, with extra declarations in its shape's style */
const vmlPicture = (rId = 'rId_image1', extra = '') =>
    `<w:r><w:pict><v:shape id="_x0000_s1026" type="#_x0000_t75" style="${extra}width:120pt;height:40pt">` +
    `<v:imagedata r:id="${rId}"/></v:shape></w:pict></w:r>`;
const ABSOLUTE = 'position:absolute;margin-left:300pt;margin-top:10pt;z-index:-251658240;';

const PNG = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x01]);
const PNG2 = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x02]);
const MEDIA = { media: { 'image1.png': PNG, 'image2.png': PNG2 } };

const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);
const occurrences = (parsed, code) => (finding(parsed, code) || { occurrences: [] }).occurrences;
const codes = parsed => plain(parsed.findings).map(f => f.code);
const images = doc => [...doc.querySelectorAll('elements image')].map(image => ({
    data: image.getAttribute('imageData'),
    width: image.getAttribute('width'),
    height: image.getAttribute('height'),
    startOffset: image.getAttribute('startOffset'),
    length: image.getAttribute('length')
}));

for (const [name, picture] of [['wrapped square', anchoredPicture()], ['behind the text', behindText()]]) {
    test(`a picture anchored ${name} in a body paragraph is reported once there, and written as an inline one is`, async () => {
        const body = p(r('Giriş')) + p(picture + r('MAHKEMESİNE'));
        const floating = await convertBody(body, MEDIA);
        const inline = await convertBody(p(r('Giriş')) + p(inlinePicture() + r('MAHKEMESİNE')), MEDIA);

        assert.deepEqual(findingSummaries(floating.parsed.findings),
            [{ code: 'floatingImages', count: 1, examples: ['MAHKEMESİNE'] }]);
        assert.deepEqual(occurrences(floating.parsed, 'floatingImages'),
            [{ example: 'MAHKEMESİNE', location: { kind: 'paragraph', paragraph: 2 } }]);
        // Same data, size and place in the text as the inline picture; the UDF is unchanged
        const at = String(floating.content.indexOf('\uFFFC'));
        assert.deepEqual(images(floating.doc), [{ data: PNG.toString('base64'), width: '72', height: '36', startOffset: at, length: '1' }]);
        assert.equal(floating.content.slice(Number(at)), '\uFFFCMAHKEMESİNE');
        assert.deepEqual(images(floating.doc), images(inline.doc));
        assert.equal(floating.xml, inline.xml);
        assert.deepEqual(findingSummaries(inline.parsed.findings), []);
    });
}

test('a VML picture is reported when its shape is absolutely positioned, and not otherwise', async () => {
    const absolute = await convertBody(p(vmlPicture('rId_image1', ABSOLUTE) + r('İmza')), MEDIA);
    assert.deepEqual(findingSummaries(absolute.parsed.findings), [{ code: 'floatingImages', count: 1, examples: ['İmza'] }]);
    assert.deepEqual(images(absolute.doc).map(({ width, height }) => [width, height]), [['120', '40']]);

    const inline = await convertBody(p(vmlPicture('rId_image1', 'margin-left:5pt;') + r('İmza')), MEDIA);
    assert.deepEqual(findingSummaries(inline.parsed.findings), []);
    assert.equal(absolute.xml, inline.xml);
    // position:relative or static isn't floating either
    const relative = await convertBody(p(vmlPicture('rId_image1', 'position:relative;') + r('İmza')), MEDIA);
    assert.deepEqual(findingSummaries(relative.parsed.findings), []);
});

test('a VML picture in an absolutely positioned v:group is reported', async () => {
    const grouped = '<w:r><w:pict><v:group style="position:absolute;margin-left:0;margin-top:0;width:200pt;height:100pt" coordsize="2000,1000">' +
        '<v:shape style="width:1000;height:500"><v:imagedata r:id="rId_image1"/></v:shape></v:group></w:pict></w:r>';
    const { doc, parsed } = await convertBody(p(grouped + r('Kaşe')), MEDIA);
    assert.equal(images(doc).length, 1);
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'floatingImages', count: 1, examples: ['Kaşe'] }]);
});

test('an anchored picture in a table cell is located at its table, row and cell', async () => {
    const body = tbl([[p(r('A')), p(r('B'))], [p(r('C')), p(anchoredPicture() + r('Mühür'))]]);
    const { parsed } = await convertBody(body, MEDIA);
    assert.deepEqual(occurrences(parsed, 'floatingImages'),
        [{ example: 'Mühür', location: { kind: 'cell', table: 1, row: 2, cell: 2 } }]);
});

test('two floating pictures count 2; one written as DrawingML with a VML fallback counts once', async () => {
    const alternate = '<w:r><mc:AlternateContent><mc:Choice Requires="wps">' + anchoredDrawing('rId_image2') + '</mc:Choice>' +
        `<mc:Fallback><w:pict><v:shape style="${ABSOLUTE}width:72pt;height:36pt"><v:imagedata r:id="rId_image2"/></v:shape></w:pict></mc:Fallback>` +
        '</mc:AlternateContent></w:r>';
    const { doc, parsed } = await convertBody(p(anchoredPicture('rId_image1') + r('Logo')) + p(alternate + r('Kaşe')), MEDIA);
    assert.equal(images(doc).length, 2);
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'floatingImages', count: 2, examples: ['Logo', 'Kaşe'] }]);
});

test('anchored charts and shapes are only unconvertedDrawing, and an anchored text box is textBoxes, not floatingImages', async () => {
    const anchoredGraphic = (uri, inner) => '<w:r><w:drawing><wp:anchor behindDoc="0"><wp:extent cx="914400" cy="457200"/><wp:wrapSquare/>' +
        `<a:graphic><a:graphicData uri="${uri}">${inner}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
    const chart = anchoredGraphic('http://schemas.openxmlformats.org/drawingml/2006/chart',
        '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId_chart1"/>');
    const shape = anchoredGraphic('http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
        '<wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:bodyPr/></wps:wsp>');
    const textBox = anchoredGraphic('http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
        `<wps:wsp><wps:txbx><w:txbxContent>${p(r('Kutu metni'))}</w:txbxContent></wps:txbx></wps:wsp>`);
    const vmlShape = `<w:r><w:pict><v:rect style="${ABSOLUTE}width:100pt;height:50pt"/></w:pict></w:r>`;

    const drawings = await convertBody(p(chart + r('Grafik')) + p(shape + r('Şekil')) + p(vmlShape + r('Dikdörtgen')), MEDIA);
    assert.deepEqual(codes(drawings.parsed), ['unconvertedDrawing']);
    assert.equal(finding(drawings.parsed, 'unconvertedDrawing').count, 3);

    const box = await convertBody(p(textBox + r('Çapa')), MEDIA);
    assert.deepEqual(findingSummaries(box.parsed.findings), [{ code: 'textBoxes', count: 1, examples: ['Kutu metni'] }]);
    assert.deepEqual(occurrences(box.parsed, 'textBoxes'), [{ example: 'Kutu metni', location: { kind: 'paragraph', paragraph: 1 } }]);
    assert.match(box.content, /Kutu metni/);
});

test('an inline picture inside an anchored text box is not a floating picture, but an anchored one is', async () => {
    const textBox = inner => '<w:r><w:drawing><wp:anchor behindDoc="0"><wp:extent cx="1828800" cy="914400"/><wp:wrapSquare/>' +
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
        `<wps:wsp><wps:txbx><w:txbxContent>${p(inner + r('Kutu'))}</w:txbxContent></wps:txbx></wps:wsp>` +
        '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
    const inline = await convertBody(p(textBox(inlinePicture()) + r('Çapa')), MEDIA);
    assert.equal(images(inline.doc).length, 1);
    assert.deepEqual(findingSummaries(inline.parsed.findings), [{ code: 'textBoxes', count: 1, examples: ['Kutu'] }]);

    const floating = await convertBody(p(textBox(anchoredPicture()) + r('Çapa')), MEDIA);
    assert.equal(images(floating.doc).length, 1);
    assert.equal(finding(floating.parsed, 'floatingImages').count, 1);
});

test('floating pictures that are not embedded are not reported: missing, hidden or in an unread branch', async () => {
    // No media part: only missingImage
    const missing = await convertBody(p(anchoredPicture('rId_nothing') + r('Logo')), MEDIA);
    assert.deepEqual(codes(missing.parsed), ['missingImage']);

    // A hidden run neither shows nor converts its picture
    const hiddenRun = `<w:r><w:rPr><w:vanish/></w:rPr>${anchoredDrawing()}</w:r>`;
    const hidden = await convertBody(p(hiddenRun + r('Logo')), MEDIA);
    assert.equal(images(hidden.doc).length, 0);
    assert.ok(!codes(hidden.parsed).includes('floatingImages'));

    // The DrawingML branch is read and is inline; the absolutely positioned VML fallback isn't read
    const alternate = '<w:r><mc:AlternateContent><mc:Choice Requires="wps">' + inlineDrawing() + '</mc:Choice>' +
        `<mc:Fallback><w:pict><v:shape style="${ABSOLUTE}width:72pt;height:36pt"><v:imagedata r:id="rId_image1"/></v:shape></w:pict></mc:Fallback>` +
        '</mc:AlternateContent></w:r>';
    const unread = await convertBody(p(alternate + r('Logo')), MEDIA);
    assert.equal(images(unread.doc).length, 1);
    assert.deepEqual(findingSummaries(unread.parsed.findings), []);
});

test('a document with one anchored and one inline picture reports only the anchored one, and writes both', async () => {
    const { doc, parsed } = await convertBody(p(anchoredPicture('rId_image1') + r('T.C.')) + p(inlinePicture('rId_image2') + r('İmza')), MEDIA);
    assert.deepEqual(images(doc).map(image => image.data), [PNG.toString('base64'), PNG2.toString('base64')]);
    assert.deepEqual(occurrences(parsed, 'floatingImages'), [{ example: 'T.C.', location: { kind: 'paragraph', paragraph: 1 } }]);
});
