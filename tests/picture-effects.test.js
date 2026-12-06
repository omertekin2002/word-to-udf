const { test } = require('node:test');
const assert = require('node:assert/strict');
const JSZip = require('jszip');
const { JSDOM } = require('jsdom');
const { loadConverter, buildDocx, assertOffsetsInBounds } = require('./helpers');

// A picture recolored, made transparent, framed or cut to a shape in Word is embedded in its
// original colors, without its frame, and reported as pictureEffects, once per picture.

const { DOMParser } = new JSDOM('').window;

const p = inner => `<w:p>${inner}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const tbl = cells => '<w:tbl><w:tblGrid>' + cells.map(() => '<w:gridCol w:w="4000"/>').join('') + '</w:tblGrid>' +
    `<w:tr>${cells.map(inner => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`).join('')}</w:tr></w:tbl>`;
const footnoteRef = id => `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const footnoteMark = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>' + r(' ');

const RECT = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';

/**
 * A run holding a 150x75 pt inline DrawingML picture, with the given a:blip content, pic:spPr
 * content (a rectangle by default), and optional a:srcRect
 */
const picture = (rId, { blip = '', spPr = RECT, srcRect = '' } = {}) =>
    '<w:r><w:drawing><wp:inline><wp:extent cx="1905000" cy="952500"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    `<pic:pic><pic:blipFill><a:blip r:embed="${rId}">${blip}</a:blip>${srcRect}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr>${spPr}</pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

/** A run holding a VML picture, with extra v:imagedata attributes, v:shape attributes, style and children */
const vmlPicture = (rId, { imageData = '', shape = '', style = '', children = '' } = {}) =>
    `<w:r><w:pict><v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:120pt;height:40pt;${style}" ${shape}>` +
    `<v:imagedata r:id="${rId}" ${imageData}/>${children}</v:shape></w:pict></w:r>`;

const PNG = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x01]);
const MEDIA = { media: { 'photo.png': PNG } };
const base64 = bytes => Buffer.from(bytes).toString('base64');

/**
 * Parse a document with the given cropper (undefined keeps the parser's own, which there is none
 * of outside a browser) and generate its UDF
 */
async function convertWith(cropImage, bodyXml, options = MEDIA) {
    const { DocxParser, UdfGenerator } = loadConverter();
    const parser = new DocxParser();
    if (cropImage !== undefined) parser.cropImage = cropImage;
    const parsed = await parser.parse(await buildDocx(bodyXml, options));
    const udf = await JSZip.loadAsync(await (await new UdfGenerator().generate(parsed)).arrayBuffer());
    const xml = await udf.file('content.xml').async('string');
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    assert.equal(doc.getElementsByTagName('parsererror').length, 0, 'content.xml must be well-formed');
    assertOffsetsInBounds({ doc, content: doc.querySelector('template > content').textContent });
    return { parsed: JSON.parse(JSON.stringify(parsed)), doc, xml };
}
const convert = (bodyXml, options) => convertWith(undefined, bodyXml, options);

const codes = parsed => parsed.findings.map(finding => finding.code);
const occurrences = (parsed, code) => {
    const finding = parsed.findings.find(entry => entry.code === code);
    return finding ? finding.occurrences : [];
};
const imageData = doc => [...doc.querySelectorAll('image')].map(image => image.getAttribute('imageData'));

// What Word writes for each of its picture adjustments
const DRAWINGML_CASES = {
    'Grayscale (a:grayscl)': { blip: '<a:grayscl/>' },
    'Washout (a:lum bright and contrast)': { blip: '<a:lum bright="70000" contrast="-70000"/>' },
    'Brightness (a:lum bright)': { blip: '<a:lum bright="20000"/>' },
    'Contrast in percent (a:lum contrast="40%")': { blip: '<a:lum contrast="40%"/>' },
    'Black and White (a:biLevel)': { blip: '<a:biLevel thresh="50000"/>' },
    'Transparency (a:alphaModFix)': { blip: '<a:alphaModFix amt="50000"/>' },
    'Recolor (a:duotone)': { blip: '<a:duotone><a:prstClr val="black"/><a:srgbClr val="C00000"/></a:duotone>' },
    'Set Transparent Color (a:clrChange)': {
        blip: '<a:clrChange><a:clrFrom><a:srgbClr val="FFFFFF"/></a:clrFrom>' +
            '<a:clrTo><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>'
    },
    'a:clrRepl': { blip: '<a:clrRepl><a:srgbClr val="000080"/></a:clrRepl>' },
    'a:alphaBiLevel': { blip: '<a:alphaBiLevel thresh="50000"/>' },
    'a:alphaInv': { blip: '<a:alphaInv/>' },
    'a:blur': { blip: '<a:blur rad="38100"/>' },
    'a:hsl': { blip: '<a:hsl sat="-50000"/>' },
    'a:tint': { blip: '<a:tint hue="0" amt="50000"/>' },
    'a solid Picture Border (a:ln with a:solidFill)': {
        spPr: RECT + '<a:ln w="28575"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'
    },
    'a gradient border (a:ln with a:gradFill)': {
        spPr: RECT + '<a:ln w="12700"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs></a:gsLst></a:gradFill></a:ln>'
    },
    'a patterned border (a:ln with a:pattFill)': {
        spPr: RECT + '<a:ln w="12700"><a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="000000"/></a:fgClr></a:pattFill></a:ln>'
    },
    'a shadow (a:effectLst)': {
        spPr: RECT + '<a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000"><a:prstClr val="black"/></a:outerShdw></a:effectLst>'
    },
    'a soft edge (a:effectLst)': { spPr: RECT + '<a:effectLst><a:softEdge rad="63500"/></a:effectLst>' },
    'Crop to Shape (a:prstGeom prst="ellipse")': { spPr: '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>' },
    'a freeform shape (a:custGeom)': { spPr: '<a:custGeom><a:pathLst/></a:custGeom>' },
    '3-D rotation (a:scene3d)': {
        spPr: RECT + '<a:scene3d><a:camera prst="perspectiveLeft"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>'
    },
    '3-D format (a:sp3d)': { spPr: RECT + '<a:sp3d prstMaterial="matte"/>' }
};

for (const [name, parts] of Object.entries(DRAWINGML_CASES)) {
    test(`a DrawingML picture with ${name} is embedded as stored and reported once as pictureEffects`, async () => {
        const { doc, parsed } = await convert(p(r('Ek-2 fotoğraf') + picture('rId_photo', parts)));
        assert.deepEqual(imageData(doc), [base64(PNG)]);
        assert.deepEqual(codes(parsed), ['pictureEffects']);
        assert.deepEqual(occurrences(parsed, 'pictureEffects'),
            [{ example: 'Ek-2 fotoğraf', location: { kind: 'paragraph', paragraph: 1 } }]);
    });
}

const VML_CASES = {
    'grayscale="t"': { imageData: 'grayscale="t"' },
    'grayscale="true"': { imageData: 'grayscale="true"' },
    'bilevel="t"': { imageData: 'bilevel="t"' },
    'a washout gain and black level': { imageData: 'gain="19661f" blacklevel="22938f"' },
    'a gain alone': { imageData: 'gain="2"' },
    'a black level alone': { imageData: 'blacklevel="-6554f"' },
    'a gamma': { imageData: 'gamma="0.5"' },
    'a chroma key (Set Transparent Color)': { imageData: 'chromakey="white"' },
    'a border (stroked="t")': { shape: 'stroked="t" strokeweight="2pt"' },
    'a border (v:stroke on="t")': { children: '<v:stroke on="t" weight="2pt"/>' },
    'a border (v:stroke with no on, in a stroked shape)': { shape: 'stroked="t"', children: '<v:stroke dashstyle="dash"/>' },
    'a shadow (v:shadow on="t")': { children: '<v:shadow on="t" offset="2pt,2pt"/>' }
};

for (const [name, parts] of Object.entries(VML_CASES)) {
    test(`a VML picture with ${name} is embedded as stored and reported once as pictureEffects`, async () => {
        const { doc, parsed } = await convert(p(r('Islak imza') + vmlPicture('rId_photo', parts)));
        assert.deepEqual(imageData(doc), [base64(PNG)]);
        assert.deepEqual(codes(parsed), ['pictureEffects']);
        assert.deepEqual(occurrences(parsed, 'pictureEffects'),
            [{ example: 'Islak imza', location: { kind: 'paragraph', paragraph: 1 } }]);
    });
}

test('identity values, an empty frame and Word 2010+ effects in a:extLst are not reported', async () => {
    const drawings = [
        {},
        { blip: '<a:lum/>' },
        { blip: '<a:lum bright="0" contrast="0"/>' },
        { blip: '<a:lum bright="0%" contrast="0"/>' },
        { blip: '<a:alphaModFix/>' },
        { blip: '<a:alphaModFix amt="100000"/>' },
        { blip: '<a:alphaModFix amt="100%"/>' },
        // Word's artistic effects and color corrections: the embedded picture already shows their result
        { blip: '<a:extLst><a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}"><a14:imgProps ' +
            'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"/></a:ext></a:extLst>' },
        { spPr: RECT + '<a:ln w="9525"><a:noFill/></a:ln>' },
        // An outline with no fill of its own, as a theme leaves it
        { spPr: RECT + '<a:ln w="9525"/>' },
        { spPr: RECT + '<a:effectLst/>' },
        { spPr: '<a:prstGeom prst="rect"/>' },
        { spPr: '<a:prstGeom/>' },
        { spPr: '' }
    ];
    const vml = [
        {},
        { imageData: 'gain="65536f" blacklevel="0" gamma="1"' },
        { imageData: 'grayscale="f" bilevel="false" chromakey=""' },
        { shape: 'stroked="f"' },
        // The miter join Word's picture shape type keeps, with the outline off
        { shape: 'stroked="f"', children: '<v:stroke joinstyle="miter"/>' },
        { children: '<v:stroke joinstyle="miter"/>' },
        { shape: 'stroked="t"', children: '<v:stroke on="f"/>' },
        { children: '<v:shadow on="f"/>' },
        { children: '<v:shadow color="black"/>' }
    ];
    const { doc, parsed } = await convert(
        drawings.map(parts => p(picture('rId_photo', parts))).join('') +
        vml.map(parts => p(vmlPicture('rId_photo', parts))).join(''));
    assert.equal(imageData(doc).length, drawings.length + vml.length);
    assert.deepEqual(parsed.findings, []);
});

test('a picture with several effects is reported once', async () => {
    const { parsed } = await convert(
        p(r('Kaşe') + picture('rId_photo', {
            blip: '<a:grayscl/><a:alphaModFix amt="40000"/>',
            spPr: '<a:prstGeom prst="ellipse"/><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>' +
                '<a:effectLst><a:glow rad="63500"><a:srgbClr val="FF0000"/></a:glow></a:effectLst>'
        })) +
        p(r('VML kaşe') + vmlPicture('rId_photo', { imageData: 'grayscale="t" chromakey="white"', shape: 'stroked="t"',
            children: '<v:shadow on="t"/>' })));
    assert.deepEqual(parsed.findings, [{
        code: 'pictureEffects', count: 2, examples: ['Kaşe', 'VML kaşe'],
        occurrences: [
            { example: 'Kaşe', location: { kind: 'paragraph', paragraph: 1 } },
            { example: 'VML kaşe', location: { kind: 'paragraph', paragraph: 2 } }
        ]
    }]);
});

test('a cropped, turned and recolored picture gets croppedImages and rotatedImages as before, plus one pictureEffects', async () => {
    const recolored = picture('rId_photo', {
        blip: '<a:grayscl/>',
        srcRect: '<a:srcRect b="25000"/>',
        spPr: '<a:xfrm rot="5400000"><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm>' + RECT
    });

    // Without a cropper, as outside a browser, all three are reported
    const whole = await convertWith(null, p(r('Tapu') + recolored));
    assert.deepEqual(imageData(whole.doc), [base64(PNG)]);
    assert.deepEqual(codes(whole.parsed), ['croppedImages', 'rotatedImages', 'pictureEffects']);
    assert.deepEqual(whole.parsed.findings.map(finding => finding.count), [1, 1, 1]);

    // With one, the crop and turn are applied and only the color change is reported
    const visible = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x02]);
    const calls = [];
    const cut = await convertWith(async (bytes, format, crop, turn) => {
        calls.push({ crop: { ...crop }, turn: { ...turn } });
        return visible;
    }, p(r('Tapu') + recolored));
    assert.deepEqual(calls, [{ crop: { left: 0, top: 0, right: 0, bottom: 0.25 }, turn: { rotation: 90, flipH: false, flipV: false } }]);
    assert.deepEqual(imageData(cut.doc), [base64(visible)]);
    assert.deepEqual(codes(cut.parsed), ['pictureEffects']);
});

test('a recolored picture alone is never passed to the cropper', async () => {
    const calls = [];
    const { doc, parsed } = await convertWith(async () => {
        calls.push(true);
        return PNG;
    }, p(picture('rId_photo', { blip: '<a:grayscl/>' })));
    assert.deepEqual(calls, []);
    assert.deepEqual(imageData(doc), [base64(PNG)]);
    assert.deepEqual(codes(parsed), ['pictureEffects']);
});

test('the content.xml is the same as for the plain picture', async () => {
    const plain = await convert(p(r('Logo') + picture('rId_photo')));
    const recolored = await convert(p(r('Logo') + picture('rId_photo', {
        blip: '<a:lum bright="70000" contrast="-70000"/>',
        spPr: RECT + '<a:ln w="28575"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'
    })));
    const vml = await convert(p(r('Logo') + vmlPicture('rId_photo', { imageData: 'gain="19661f" blacklevel="22938f"' })));
    const plainVml = await convert(p(r('Logo') + vmlPicture('rId_photo')));
    assert.equal(recolored.xml, plain.xml);
    assert.equal(vml.xml, plainVml.xml);
});

test('pictures that aren\'t embedded are not reported: hidden, missing, or a chart', async () => {
    const chart = '<w:r><w:drawing><wp:inline><wp:extent cx="5486400" cy="3200400"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
        '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdChart"/>' +
        '<a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>' +
        '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const hidden = picture('rId_photo', { blip: '<a:grayscl/>' }).replace('<w:r>', '<w:r><w:rPr><w:vanish/></w:rPr>');
    const { parsed } = await convert(
        p(r('Gizli') + hidden) +
        p(r('Kayıp') + picture('rId_nowhere', { blip: '<a:grayscl/>' })) +
        p(r('VML kayıp') + vmlPicture('rId_nowhere', { imageData: 'grayscale="t"' })) +
        p(r('Grafik') + chart));
    assert.deepEqual(codes(parsed).filter(code => code === 'pictureEffects'), []);
    assert.deepEqual(codes(parsed), ['hiddenText', 'missingImage', 'unconvertedDrawing']);
});

test('a recolored picture in a table cell, the converted header and a footnote is reported there', async () => {
    const grayscale = rId => picture(rId, { blip: '<a:grayscl/>' });
    const options = {
        media: { 'photo.png': PNG },
        files: { 'word/media/note.png': PNG },
        footnoteRels: { rIdNotePic: 'media/note.png' },
        footnotes: { 1: p(footnoteMark + r('Dipnot görseli') + vmlPicture('rIdNotePic', { imageData: 'bilevel="t"' })) },
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1',
            inner: p(r('Büro logosu') + grayscale('rIdLogo')), rels: { rIdLogo: 'media/photo.png' } }]
    };
    const { doc, parsed } = await convert(
        p(r('Metin') + footnoteRef(1)) + tbl([p(r('Hücre')), p(r('Ekran görüntüsü') + grayscale('rId_photo'))]),
        options);
    assert.equal(imageData(doc).length, 3);
    // A note's findings are recorded at its reference, in the first paragraph
    assert.deepEqual(occurrences(parsed, 'pictureEffects'), [
        { example: 'Dipnot görseli', location: { kind: 'paragraph', paragraph: 1, note: { kind: 'footnote' } } },
        { example: 'Büro logosu', location: { kind: 'header' } },
        { example: 'Ekran görüntüsü', location: { kind: 'cell', table: 1, row: 1, cell: 2 } }
    ]);
});

test('a shape filled with a picture is reported from its own outline', async () => {
    const shape = '<w:r><w:drawing><wp:inline><wp:extent cx="1905000" cy="952500"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
        '<wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm>' +
        '<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:blipFill><a:blip r:embed="rId_photo"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>' +
        '</wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    const { doc, parsed } = await convert(p(r('Yuvarlak') + shape));
    assert.deepEqual(imageData(doc), [base64(PNG)]);
    assert.deepEqual(codes(parsed), ['pictureEffects']);
});
