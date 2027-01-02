const { test } = require('node:test');
const assert = require('node:assert/strict');
const JSZip = require('jszip');
const { JSDOM } = require('jsdom');
const { loadConverter, buildDocx, assertOffsetsInBounds } = require('./helpers');

const { DOMParser } = new JSDOM('').window;

const p = inner => `<w:p>${inner}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const tbl = cells => '<w:tbl><w:tblGrid>' + cells.map(() => '<w:gridCol w:w="4000"/>').join('') + '</w:tblGrid>' +
    `<w:tr>${cells.map(inner => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`).join('')}</w:tr></w:tbl>`;

/** A run holding a DrawingML picture of the given size in EMUs, with an optional a:srcRect */
const picture = (rId, srcRect = '', cx = 952500, cy = 952500) => '<w:r><w:drawing><wp:inline>' +
    `<wp:extent cx="${cx}" cy="${cy}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic><pic:blipFill><a:blip r:embed="${rId}"/>${srcRect}<a:stretch><a:fillRect/></a:stretch></pic:blipFill></pic:pic>` +
    '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const srcRect = attributes => `<a:srcRect ${Object.entries(attributes).map(([name, value]) => `${name}="${value}"`).join(' ')}/>`;
const RIGHT_HALF = srcRect({ r: 50000 });

/** A run holding a VML picture whose v:imagedata has the given extra attributes */
const vmlPicture = (rId, attributes = '') => '<w:r><w:pict><v:shape style="width:120pt;height:40pt">' +
    `<v:imagedata r:id="${rId}" ${attributes}/></v:shape></w:pict></w:r>`;

/** A run holding a text box whose paragraph shows the given run */
const textBox = inner => '<w:r><w:drawing><wp:inline><wp:extent cx="1828800" cy="914400"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    `<wps:wsp><wps:txbx><w:txbxContent>${p(inner)}</w:txbxContent></wps:txbx></wps:wsp>` +
    '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';

const PNG = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x01]);
const JPEG = Buffer.from([0xFF, 0xD8, 0xFF, 0xE0, 0x01]);
const GIF = Buffer.from('GIF89a\x01', 'latin1');
const BMP = Buffer.from('BM\x3A\x00\x00\x00', 'latin1');
const WEBP = Buffer.from('RIFF\x1A\x00\x00\x00WEBPVP8L', 'latin1');
const TIFF = Buffer.from([0x49, 0x49, 0x2A, 0x00, 0x08]);
const SIGNATURES = { PNG: [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A], JPEG: [0xFF, 0xD8, 0xFF, 0xE0] };

/**
 * A cropper that records each call and returns a picture of the format the canvas pass writes
 * (the same for PNG and JPEG, PNG for GIF, BMP and WebP) whose last bytes tell which crop made it
 */
function fakeCropper() {
    const calls = [];
    const cropImage = async (bytes, format, crop) => {
        calls.push({ data: Buffer.from(bytes).toString('base64'), format, crop: { ...crop } });
        return cropped(format, crop);
    };
    return { calls, cropImage };
}
const cropped = (format, crop) => Buffer.from([...SIGNATURES[format === 'JPEG' ? 'JPEG' : 'PNG'],
    ...['left', 'top', 'right', 'bottom'].map(edge => Math.round(crop[edge] * 100))]);
const base64 = bytes => bytes.toString('base64');

/**
 * Parse a document with the given cropper (undefined keeps the parser's own, which there is
 * none of outside a browser) and generate its UDF
 */
async function convertWith(cropImage, bodyXml, options) {
    const { DocxParser, UdfGenerator } = loadConverter();
    const parser = new DocxParser();
    if (cropImage !== undefined) parser.cropImage = cropImage;
    const parsed = await parser.parse(await buildDocx(bodyXml, options));
    const blob = await new UdfGenerator().generate(parsed);
    const udf = await JSZip.loadAsync(await blob.arrayBuffer());
    const xml = await udf.file('content.xml').async('string');
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    assert.equal(doc.getElementsByTagName('parsererror').length, 0, 'content.xml must be well-formed');
    const content = doc.querySelector('template > content').textContent;
    assertOffsetsInBounds({ doc, content });
    return { parsed: JSON.parse(JSON.stringify(parsed)), doc, xml };
}

const images = doc => [...doc.querySelectorAll('image')].map(image => ({
    data: image.getAttribute('imageData'),
    width: image.getAttribute('width'),
    height: image.getAttribute('height')
}));
const croppedNotes = parsed => parsed.findings.filter(finding => finding.code === 'croppedImages');
const codes = parsed => parsed.findings.map(finding => finding.code);

test('a PNG cropped with a:srcRect is embedded as only its visible part, sized by its extent, with no note', async () => {
    const { calls, cropImage } = fakeCropper();
    const { doc, parsed } = await convertWith(cropImage, p(r('Ek-1 ekran görüntüsü:') + picture('rId_photo', RIGHT_HALF)),
        { media: { 'photo.png': PNG } });
    assert.deepEqual(calls, [{ data: base64(PNG), format: 'PNG', crop: { left: 0, top: 0, right: 0.5, bottom: 0 } }]);
    assert.deepEqual(images(doc), [{ data: base64(cropped('PNG', { left: 0, top: 0, right: 0.5, bottom: 0 })), width: '75', height: '75' }]);
    assert.deepEqual(parsed.findings, []);
});

test('a cropped JPEG stays JPEG, and each edge of a:srcRect is read, a missing one as 0', async () => {
    const { calls, cropImage } = fakeCropper();
    const { doc, parsed } = await convertWith(cropImage,
        p(picture('rId_scan', srcRect({ l: 10000, t: 25000, b: 12500 }), 1905000, 952500)), { media: { 'scan.jpeg': JPEG } });
    const crop = { left: 0.1, top: 0.25, right: 0, bottom: 0.125 };
    assert.deepEqual(calls, [{ data: base64(JPEG), format: 'JPEG', crop }]);
    assert.deepEqual(images(doc), [{ data: base64(cropped('JPEG', crop)), width: '150', height: '75' }]);
    assert.deepEqual(parsed.findings, []);
});

test('percentage-string a:srcRect edges ("50%", "12.5%", "-10%", "0%") are applied the same as thousandths', async () => {
    const { calls, cropImage } = fakeCropper();
    const { doc, parsed } = await convertWith(cropImage,
        p(picture('rId_photo', srcRect({ r: '50%', t: '12.5%', b: '0%' }))) +
        p(picture('rId_photo', srcRect({ l: '0%', r: '-0%' }))) +
        p(r('Dolgu') + picture('rId_photo', srcRect({ l: '-10%', r: '20%' }))),
        { media: { 'photo.png': PNG } });
    const crop = { left: 0, top: 0.125, right: 0.5, bottom: 0 };
    const padded = { left: -0.1, top: 0, right: 0.2, bottom: 0 };
    assert.deepEqual(calls.map(call => call.crop), [crop, padded]);
    assert.deepEqual(images(doc).map(image => image.data), [base64(cropped('PNG', crop)), base64(PNG), base64(cropped('PNG', padded))]);
    assert.deepEqual(parsed.findings, []);
});

/** A shape filled with a picture stretched with the given a:fillRect offsets, as Format Shape › Picture fill gives */
const filledShape = (rId, offsets, crop = '') => '<w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr>' +
    '<a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"/>' +
    `<a:blipFill><a:blip r:embed="${rId}"/>${crop}<a:stretch><a:fillRect ${offsets}/></a:stretch></a:blipFill></wps:spPr><wps:bodyPr/></wps:wsp>` +
    '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';

test('the part of a picture that negative fill offsets put outside its shape is cut off, inside its own crop', async () => {
    const media = { media: { 'photo.png': PNG } };
    const cropOf = async run => {
        const { calls, cropImage } = fakeCropper();
        const { parsed, doc } = await convertWith(cropImage, p(r('Kroki') + run), media);
        assert.deepEqual(parsed.findings, []);
        assert.deepEqual(images(doc).map(({ width, height }) => [width, height]), [['75', '75']]);
        return calls.map(({ crop }) => crop);
    };
    const none = { left: 0, top: 0, right: 0, bottom: 0 };
    assert.deepEqual(await cropOf(filledShape('rId_photo', 'r="-100000"')), [{ ...none, right: 0.5 }]);
    assert.deepEqual(await cropOf(filledShape('rId_photo', 'l="-50%" r="-50%"')), [{ ...none, left: 0.25, right: 0.25 }]);
    assert.deepEqual(await cropOf(filledShape('rId_photo', 't="-300000"')), [{ ...none, top: 0.75 }]);
    // The offsets move what the crop leaves: half of the left half
    assert.deepEqual(await cropOf(filledShape('rId_photo', 'r="-100000"', RIGHT_HALF)), [{ ...none, right: 0.75 }]);
    // Moved to the left: one half is outside, and room is left on the right
    assert.deepEqual(await cropOf(filledShape('rId_photo', 'l="-50000" r="50000"')), [{ ...none, left: 0.5 }]);
    // A pic:pic has the same fill
    const own = picture('rId_photo').replace('<a:fillRect/>', '<a:fillRect b="-100000"/>');
    assert.deepEqual(await cropOf(own), [{ ...none, bottom: 0.5 }]);
    // Room around the picture hides nothing, nor does an offset that leaves no picture
    for (const offsets of ['', 'l="0" r="0%"', 'l="10000" r="10000"', 'l="150000" r="-50000"']) {
        assert.deepEqual(await cropOf(filledShape('rId_photo', offsets)), [], offsets);
    }
    // Not cut without a cropper, and so noted
    const { parsed } = await convertWith(undefined, p(r('Kroki') + filledShape('rId_photo', 'r="-100000"')), media);
    assert.deepEqual(parsed.findings.map(({ code, count }) => [code, count]), [['croppedImages', 1]]);
});

test('each drawing of one media part gets its own crop; an uncropped one keeps the original; a repeated crop is cut once', async () => {
    const { calls, cropImage } = fakeCropper();
    const left = srcRect({ l: 50000 });
    const { doc } = await convertWith(cropImage,
        p(picture('rId_photo', RIGHT_HALF)) + p(picture('rId_photo')) + p(picture('rId_photo', left)) + p(picture('rId_photo', RIGHT_HALF)),
        { media: { 'photo.png': PNG } });
    const rightCrop = { left: 0, top: 0, right: 0.5, bottom: 0 };
    const leftCrop = { left: 0.5, top: 0, right: 0, bottom: 0 };
    assert.deepEqual(images(doc).map(image => image.data),
        [base64(cropped('PNG', rightCrop)), base64(PNG), base64(cropped('PNG', leftCrop)), base64(cropped('PNG', rightCrop))]);
    assert.deepEqual(calls.map(call => call.crop), [rightCrop, leftCrop]);
});

test('a picture with no a:srcRect, or one whose edges are all 0, is embedded byte for byte and never cropped', async () => {
    const { calls, cropImage } = fakeCropper();
    const { doc, parsed } = await convertWith(cropImage,
        p(picture('rId_photo')) + p(picture('rId_photo', srcRect({ l: 0, t: 0, r: 0, b: 0 }))) + p(picture('rId_photo', '<a:srcRect/>')),
        { media: { 'photo.png': PNG } });
    assert.deepEqual(images(doc).map(image => image.data), [base64(PNG), base64(PNG), base64(PNG)]);
    assert.deepEqual(calls, []);
    assert.deepEqual(parsed.findings, []);
});

test('with no cropper, as outside a browser, a cropped picture is embedded whole and reported where it is', async () => {
    const { doc, parsed } = await convertWith(undefined, p(r('Önce')) + p(r('WhatsApp yazışması') + picture('rId_photo', RIGHT_HALF)),
        { media: { 'photo.png': PNG } });
    assert.deepEqual(images(doc).map(image => image.data), [base64(PNG)]);
    assert.deepEqual(croppedNotes(parsed), [{
        code: 'croppedImages', count: 1, examples: ['WhatsApp yazışması'],
        occurrences: [{ example: 'WhatsApp yazışması', location: { kind: 'paragraph', paragraph: 2 } }]
    }]);
});

for (const [name, cropImage] of [
    ['throws', async () => { throw new Error('decode failed'); }],
    ['gives back another format', async () => cropped('PNG', { left: 0, top: 0, right: 0, bottom: 0 })],
    ['gives back nothing', async () => new Uint8Array(0)]
]) {
    test(`a cropper that ${name} leaves the whole picture embedded and reported, and the conversion goes on`, async () => {
        const { doc, parsed } = await convertWith(cropImage, p(r('Banka dökümü') + picture('rId_scan', RIGHT_HALF)) + p(r('Sonraki')),
            { media: { 'scan.jpg': JPEG } });
        assert.deepEqual(images(doc).map(image => image.data), [base64(JPEG)]);
        assert.deepEqual(codes(parsed), ['croppedImages']);
        assert.deepEqual(croppedNotes(parsed)[0].occurrences,
            [{ example: 'Banka dökümü', location: { kind: 'paragraph', paragraph: 1 } }]);
    });
}

test('a crop that pads outward is applied; one that leaves nothing, or of a TIFF, is reported and never cut', async () => {
    const { calls, cropImage } = fakeCropper();
    const { doc, parsed } = await convertWith(cropImage,
        p(r('Dolgu') + picture('rId_photo', srcRect({ l: -10000, r: 20000 }))) +
        p(r('Boş') + picture('rId_photo', srcRect({ l: 60000, r: 40000 }))) +
        p(r('Dikey') + picture('rId_photo', srcRect({ t: 70000, b: 50000 }))) +
        p(r('Faks') + picture('rId_fax', RIGHT_HALF)),
        { media: { 'photo.png': PNG, 'fax.tif': TIFF } });
    const padded = { left: -0.1, top: 0, right: 0.2, bottom: 0 };
    assert.deepEqual(calls.map(call => call.crop), [padded]);
    assert.deepEqual(images(doc).map(image => image.data), [base64(cropped('PNG', padded)), base64(PNG), base64(PNG), base64(TIFF)]);
    assert.deepEqual(codes(parsed), ['unsupportedImage', 'croppedImages']);
    assert.deepEqual(croppedNotes(parsed)[0].occurrences.map(({ example, location }) => [example, location.paragraph]),
        [['Boş', 2], ['Dikey', 3], ['Faks', 4]]);
});

test('a VML picture cropped with v:imagedata crop attributes is cut; one with zero crops is kept, one that can\'t be read reported', async () => {
    const { calls, cropImage } = fakeCropper();
    const { doc, parsed } = await convertWith(cropImage,
        p(r('Eski resim') + vmlPicture('rId_photo', 'cropleft="10923f" cropbottom=".25"')) +
        p(r('Kırpılmamış') + vmlPicture('rId_photo', 'cropright="0" croptop="0f"')) +
        p(r('Yüzde') + vmlPicture('rId_photo', 'croptop="5%"')) +
        p(r('Okunamayan') + vmlPicture('rId_photo', 'croptop="çok"')),
        { media: { 'photo.png': PNG } });
    const first = { left: 10923 / 65536, top: 0, right: 0, bottom: 0.25 };
    const percent = { left: 0, top: 0.05, right: 0, bottom: 0 };
    assert.deepEqual(calls.map(call => call.crop), [first, percent]);
    assert.deepEqual(images(doc).map(image => image.data),
        [base64(cropped('PNG', first)), base64(PNG), base64(cropped('PNG', percent)), base64(PNG)]);
    assert.deepEqual(croppedNotes(parsed)[0].occurrences.map(({ example, location }) => [example, location.paragraph]),
        [['Okunamayan', 4]]);
});

test('cropped pictures in a table cell, a text box and the header are cut; a failing crop is reported in the cell or header', async () => {
    const options = {
        media: { 'photo.png': PNG },
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1',
            inner: p(r('Büro') + picture('rIdLogo', srcRect({ b: 50000 }))), rels: { rIdLogo: 'media/photo.png' } }]
    };
    const body = p(r('Metin')) + tbl([p(r('Hücre')), p(r('Ekran') + picture('rId_photo', RIGHT_HALF))]) +
        p(textBox(r('Kutu') + picture('rId_photo', srcRect({ t: 50000 }))));

    const { calls, cropImage } = fakeCropper();
    const { doc, parsed } = await convertWith(cropImage, body, options);
    assert.deepEqual(calls.map(call => call.crop), [
        { left: 0, top: 0, right: 0, bottom: 0.5 },
        { left: 0, top: 0, right: 0.5, bottom: 0 },
        { left: 0, top: 0.5, right: 0, bottom: 0 }
    ]);
    const shown = images(doc).map(image => image.data);
    assert.equal(shown.length, 3);
    assert.ok(!shown.includes(base64(PNG)), 'no picture is embedded whole');
    assert.deepEqual(parsed.findings.map(finding => finding.code), ['textBoxes']);

    const failed = await convertWith(undefined, body, options);
    assert.deepEqual(images(failed.doc).map(image => image.data), [base64(PNG), base64(PNG), base64(PNG)]);
    const locations = croppedNotes(failed.parsed)[0].occurrences.map(occurrence => occurrence.location);
    assert.deepEqual(locations.slice(0, 2), [{ kind: 'header' }, { kind: 'cell', table: 1, row: 1, cell: 2 }]);
    assert.equal(locations.length, 3);
    assert.equal(croppedNotes(failed.parsed)[0].count, 3);
});

test('the cropped picture writes no new element or attribute', async () => {
    const { cropImage } = fakeCropper();
    const plainXml = (await convertWith(cropImage, p(picture('rId_photo')), { media: { 'photo.png': PNG } })).xml;
    const croppedXml = (await convertWith(cropImage, p(picture('rId_photo', RIGHT_HALF)), { media: { 'photo.png': PNG } })).xml;
    const shape = xml => xml.replace(/imageData="[^"]*"/g, 'imageData=""');
    assert.equal(shape(croppedXml), shape(plainXml));
});

// GIF, BMP and WebP: UDF defines only PNG and JPEG, so the canvas pass writes them as PNG

const WHOLE = { left: 0, top: 0, right: 0, bottom: 0 };
const footnoteRef = id => `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const footnoteMark = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>';
const unsupported = parsed => parsed.findings.filter(finding => finding.code === 'unsupportedImage')
    .map(({ count, examples }) => ({ count, examples }));

test('a GIF, BMP and WebP picture with nothing else to apply goes through the cropper whole and is written as PNG, with no note', async () => {
    const { calls, cropImage } = fakeCropper();
    const { doc, parsed } = await convertWith(cropImage,
        p(r('Baro logosu') + picture('rId_logo')) + p(r('Kaşe') + picture('rId_stamp')) + p(r('İmza') + picture('rId_sign')),
        { media: { 'logo.gif': GIF, 'stamp.bmp': BMP, 'sign.webp': WEBP } });
    assert.deepEqual(calls, [
        { data: base64(GIF), format: 'GIF', crop: WHOLE },
        { data: base64(BMP), format: 'BMP', crop: WHOLE },
        { data: base64(WEBP), format: 'WebP', crop: WHOLE }
    ]);
    assert.deepEqual(images(doc), Array(3).fill({ data: base64(cropped('PNG', WHOLE)), width: '75', height: '75' }));
    assert.deepEqual(parsed.findings, []);
});

test('a cropped GIF is cut and written as PNG in one pass, with no croppedImages or unsupportedImage note', async () => {
    const { calls, cropImage } = fakeCropper();
    const { doc, parsed } = await convertWith(cropImage, p(r('Logo') + picture('rId_logo', RIGHT_HALF)), { media: { 'logo.gif': GIF } });
    const crop = { left: 0, top: 0, right: 0.5, bottom: 0 };
    assert.deepEqual(calls, [{ data: base64(GIF), format: 'GIF', crop }]);
    assert.deepEqual(images(doc), [{ data: base64(cropped('PNG', crop)), width: '75', height: '75' }]);
    assert.deepEqual(parsed.findings, []);
});

test('one GIF part shown twice, in the body and a VML picture, is converted once', async () => {
    const { calls, cropImage } = fakeCropper();
    const { doc, parsed } = await convertWith(cropImage, p(picture('rId_logo')) + p(r('Tekrar') + picture('rId_logo')) +
        p(vmlPicture('rId_logo')), { media: { 'logo.gif': GIF } });
    assert.equal(calls.length, 1);
    assert.deepEqual(images(doc).map(image => image.data), Array(3).fill(base64(cropped('PNG', WHOLE))));
    assert.deepEqual(parsed.findings, []);
});

test('without a cropper, or one that fails or gives back other than PNG, a GIF, BMP or WebP is embedded as stored and reported with its format', async () => {
    const croppers = {
        'no cropper': undefined,
        'a cropper that throws': async () => { throw new Error('decode failed'); },
        'a cropper that gives back the GIF': async bytes => bytes,
        'a cropper that gives back a JPEG': async () => cropped('JPEG', WHOLE),
        'a cropper that gives back nothing': async () => new Uint8Array(0)
    };
    const warn = console.warn;
    console.warn = () => {};
    try {
        for (const [name, cropImage] of Object.entries(croppers)) {
            const { doc, parsed } = await convertWith(cropImage,
                p(r('Logo') + picture('rId_logo')) + p(r('Kaşe') + picture('rId_stamp')) + p(r('İmza') + picture('rId_sign', RIGHT_HALF)),
                { media: { 'logo.gif': GIF, 'stamp.bmp': BMP, 'sign.webp': WEBP } });
            assert.deepEqual(images(doc).map(image => image.data), [base64(GIF), base64(BMP), base64(WEBP)], name);
            assert.deepEqual(unsupported(parsed), [{ count: 3, examples: ['GIF', 'BMP', 'WebP'] }], name);
            assert.deepEqual(parsed.findings.find(finding => finding.code === 'unsupportedImage').occurrences,
                [['GIF', 1], ['BMP', 2], ['WebP', 3]].map(([example, paragraph]) => ({ example, location: { kind: 'paragraph', paragraph } })), name);
            assert.deepEqual(codes(parsed), ['unsupportedImage', 'croppedImages'], name);
        }
    } finally {
        console.warn = warn;
    }
});

test('a TIFF, EMF or SVG picture never reaches the cropper and is reported as before', async () => {
    const { calls, cropImage } = fakeCropper();
    const EMF = Buffer.concat([Buffer.from([0x01, 0x00, 0x00, 0x00]), Buffer.alloc(36), Buffer.from(' EMF', 'latin1'), Buffer.alloc(8)]);
    const SVG = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg"/>');
    const { doc, parsed } = await convertWith(cropImage, p(picture('rId_fax')) + p(picture('rId_chart')) + p(picture('rId_icon')),
        { media: { 'fax.tif': TIFF, 'chart.emf': EMF, 'icon.svg': SVG } });
    assert.deepEqual(calls, []);
    assert.deepEqual(images(doc).map(image => image.data), [base64(TIFF), base64(EMF), base64(SVG)]);
    assert.deepEqual(unsupported(parsed), [{ count: 3, examples: ['TIFF', 'EMF', 'SVG'] }]);
});

test('a GIF in the header, a table cell and a footnote is written as PNG; without a cropper each is reported where it is', async () => {
    const options = {
        media: { 'logo.gif': GIF },
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1',
            inner: p(r('Büro') + picture('rIdLogo')), rels: { rIdLogo: 'media/logo.gif' } }],
        footnotes: { 1: p(footnoteMark + r(' Ek') + picture('rIdNoteLogo')) },
        footnoteRels: { rIdNoteLogo: 'media/logo.gif' }
    };
    const body = p(r('Metin') + footnoteRef(1)) + tbl([p(r('Hücre')), p(r('Logo') + picture('rId_logo'))]);

    const { calls, cropImage } = fakeCropper();
    const { doc, parsed } = await convertWith(cropImage, body, options);
    assert.ok(calls.length >= 1 && calls.every(call => call.format === 'GIF'));
    const shown = images(doc).map(image => image.data);
    assert.equal(shown.length, 3);
    assert.ok(shown.every(data => data === base64(cropped('PNG', WHOLE))), 'every GIF is written as PNG');
    assert.deepEqual(unsupported(parsed), []);

    const plain = await convertWith(undefined, body, options);
    assert.deepEqual(images(plain.doc).map(image => image.data), Array(3).fill(base64(GIF)));
    const locations = plain.parsed.findings.find(finding => finding.code === 'unsupportedImage').occurrences
        .map(occurrence => occurrence.location);
    assert.deepEqual(new Set(locations.map(location => JSON.stringify(location))), new Set([
        { kind: 'header' },
        { kind: 'paragraph', paragraph: 1, note: { kind: 'footnote' } },
        { kind: 'cell', table: 1, row: 1, cell: 2 }
    ].map(location => JSON.stringify(location))));
});
