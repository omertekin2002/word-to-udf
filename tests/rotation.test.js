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

/** An a:xfrm with the given attributes, as Word writes it in a picture's pic:spPr */
const xfrm = (attributes = {}) => `<a:xfrm ${Object.entries(attributes).map(([name, value]) => `${name}="${value}"`).join(' ')}>` +
    '<a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm>';

/**
 * A run holding a 150x75 pt DrawingML picture (inline, or anchored with `anchor`), with an
 * optional a:srcRect and pic:spPr content
 */
const picture = (rId, { spPr = '', srcRect = '', anchor = false, cx = 1905000, cy = 952500 } = {}) => {
    const tag = anchor ? 'wp:anchor' : 'wp:inline';
    return `<w:r><w:drawing><${tag}><wp:extent cx="${cx}" cy="${cy}"/>` +
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        `<pic:pic><pic:blipFill><a:blip r:embed="${rId}"/>${srcRect}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
        `<pic:spPr>${spPr}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
        `</a:graphicData></a:graphic></${tag}></w:drawing></w:r>`;
};

/** A run holding a VML picture whose v:shape has the given extra style */
const vmlPicture = (rId, style = '') => `<w:r><w:pict><v:shape style="width:120pt;height:40pt;${style}">` +
    `<v:imagedata r:id="${rId}"/></v:shape></w:pict></w:r>`;

const PNG = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x01]);
const JPEG = Buffer.from([0xFF, 0xD8, 0xFF, 0xE0, 0x01]);
const TIFF = Buffer.from([0x49, 0x49, 0x2A, 0x00, 0x08]);
const EMF = Buffer.concat([Buffer.from([0x01, 0x00, 0x00, 0x00]), Buffer.alloc(36), Buffer.from([0x20, 0x45, 0x4D, 0x46]), Buffer.alloc(8)]);
const SIGNATURES = { PNG: [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A], JPEG: [0xFF, 0xD8, 0xFF, 0xE0] };
const NO_CROP = { left: 0, top: 0, right: 0, bottom: 0 };

/**
 * A transformer that records each call and returns a picture of the requested format whose last
 * bytes tell which crop and turn made it
 */
function fakeTransformer() {
    const calls = [];
    const cropImage = async (bytes, format, crop, turn) => {
        calls.push({ data: Buffer.from(bytes).toString('base64'), format, crop: { ...crop }, turn: JSON.parse(JSON.stringify(turn)) });
        return transformed(format, crop, turn);
    };
    return { calls, cropImage };
}
const transformed = (format, crop, turn) => Buffer.from([...SIGNATURES[format === 'JPEG' ? 'JPEG' : 'PNG'],
    ...['left', 'top', 'right', 'bottom'].map(edge => Math.round(crop[edge] * 100)),
    turn.rotation / 90, turn.flipH ? 1 : 0, turn.flipV ? 1 : 0]);
const turn = (rotation, flipH = false, flipV = false, box = null) => ({ rotation, flipH, flipV, ...(box ? { box } : {}) });
const base64 = bytes => bytes.toString('base64');

/**
 * Parse a document with the given transformer (undefined keeps the parser's own, which there is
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
const notes = (parsed, code) => parsed.findings.filter(finding => finding.code === code);
const codes = parsed => parsed.findings.map(finding => finding.code);
const where = (parsed, code) => notes(parsed, code).flatMap(note => note.occurrences)
    .map(({ example, location }) => [example, location.paragraph]);

test('a PNG turned 90 degrees (rot="5400000") is turned and written with its extent swapped, with no note', async () => {
    const { calls, cropImage } = fakeTransformer();
    const { doc, parsed } = await convertWith(cropImage,
        p(r('Ek-1 tapu:') + picture('rId_scan', { spPr: xfrm({ rot: 5400000 }) })), { media: { 'scan.png': PNG } });
    assert.deepEqual(calls, [{ data: base64(PNG), format: 'PNG', crop: NO_CROP, turn: turn(90) }]);
    assert.deepEqual(images(doc), [{ data: base64(transformed('PNG', NO_CROP, turn(90))), width: '75', height: '150' }]);
    assert.deepEqual(parsed.findings, []);
});

test('rot is normalised modulo a full turn: 180 keeps the extent, 270 swaps it, -90 is 270 and 450 is 90', async () => {
    const { calls, cropImage } = fakeTransformer();
    const { doc, parsed } = await convertWith(cropImage,
        [10800000, 16200000, -5400000, 27000000, 21600000].map(rot => p(picture('rId_scan', { spPr: xfrm({ rot }) }))).join(''),
        { media: { 'scan.png': PNG } });
    assert.deepEqual(calls.map(call => call.turn), [turn(180), turn(270), turn(90)]);
    assert.deepEqual(images(doc), [
        { data: base64(transformed('PNG', NO_CROP, turn(180))), width: '150', height: '75' },
        { data: base64(transformed('PNG', NO_CROP, turn(270))), width: '75', height: '150' },
        { data: base64(transformed('PNG', NO_CROP, turn(270))), width: '75', height: '150' },
        { data: base64(transformed('PNG', NO_CROP, turn(90))), width: '75', height: '150' },
        // A whole turn is no turn
        { data: base64(PNG), width: '150', height: '75' }
    ]);
    assert.deepEqual(parsed.findings, []);
});

test('flipH and flipV are applied with no note; flipH with rot="5400000" is passed as one transform, flip then turn', async () => {
    const { calls, cropImage } = fakeTransformer();
    const { doc, parsed } = await convertWith(cropImage,
        p(picture('rId_photo', { spPr: xfrm({ flipH: 1 }) })) +
        p(picture('rId_scan', { spPr: xfrm({ flipV: 'true' }) })) +
        p(picture('rId_photo', { spPr: xfrm({ rot: 5400000, flipH: 1 }) })),
        { media: { 'photo.png': PNG, 'scan.jpg': JPEG } });
    assert.deepEqual(calls.map(({ format, turn: t }) => [format, t]),
        [['PNG', turn(0, true)], ['JPEG', turn(0, false, true)], ['PNG', turn(90, true)]]);
    assert.deepEqual(images(doc), [
        { data: base64(transformed('PNG', NO_CROP, turn(0, true))), width: '150', height: '75' },
        { data: base64(transformed('JPEG', NO_CROP, turn(0, false, true))), width: '150', height: '75' },
        { data: base64(transformed('PNG', NO_CROP, turn(90, true))), width: '75', height: '150' }
    ]);
    assert.deepEqual(parsed.findings, []);
});

test('a cropped and turned picture is transformed in one pass, crop then turn, with no note', async () => {
    const { calls, cropImage } = fakeTransformer();
    const crop = { left: 0, top: 0, right: 0.5, bottom: 0 };
    const { doc, parsed } = await convertWith(cropImage,
        p(picture('rId_scan', { srcRect: '<a:srcRect r="50000"/>', spPr: xfrm({ rot: 16200000 }) })),
        { media: { 'scan.jpeg': JPEG } });
    assert.deepEqual(calls, [{ data: base64(JPEG), format: 'JPEG', crop, turn: turn(270) }]);
    assert.deepEqual(images(doc), [{ data: base64(transformed('JPEG', crop, turn(270))), width: '75', height: '150' }]);
    assert.deepEqual(parsed.findings, []);
});

test('a rotation that is not a quarter turn is applied, with its flips and crop, and written with the box around it', async () => {
    const { calls, cropImage } = fakeTransformer();
    const crop = { left: 0.1, top: 0, right: 0, bottom: 0 };
    const box = { width: 150, height: 75 };
    const { doc, parsed } = await convertWith(cropImage,
        p(r('Kaşe') + picture('rId_stamp', { spPr: xfrm({ rot: 180000 }) })) +
        p(r('Eğik tarama') + picture('rId_stamp', { srcRect: '<a:srcRect l="10000"/>', spPr: xfrm({ rot: 180000, flipH: 1 }) })),
        { media: { 'stamp.png': PNG } });
    assert.deepEqual(calls.map(call => [call.crop, call.turn]),
        [[NO_CROP, turn(3, false, false, box)], [crop, turn(3, true, false, box)]]);
    // 150·cos 3° + 75·sin 3° by 150·sin 3° + 75·cos 3°
    assert.deepEqual(images(doc), [
        { data: base64(transformed('PNG', NO_CROP, turn(3))), width: '154', height: '83' },
        { data: base64(transformed('PNG', crop, turn(3, true))), width: '154', height: '83' }
    ]);
    assert.deepEqual(parsed.findings, []);

    // Where it can't be drawn it keeps its size, and is reported
    const plain = await convertWith(null, p(r('Kaşe') + picture('rId_stamp', { spPr: xfrm({ rot: 180000 }) })), { media: { 'stamp.png': PNG } });
    assert.deepEqual(images(plain.doc), [{ data: base64(PNG), width: '150', height: '75' }]);
    assert.deepEqual(where(plain.parsed, 'rotatedImages'), [['Kaşe', 1]]);
});

test('a turn a rounding error away from a quarter turn is that quarter turn, and one that close to none is none', async () => {
    const { calls, cropImage } = fakeTransformer();
    const { doc, parsed } = await convertWith(cropImage,
        p([1, 21599999, 16200001].map(rot => picture('rId_photo', { spPr: xfrm({ rot }) })).join('')), { media: { 'photo.png': PNG } });
    assert.deepEqual(calls.map(call => call.turn), [turn(270)]);
    assert.deepEqual(images(doc).map(image => [image.width, image.height]), [['150', '75'], ['150', '75'], ['75', '150']]);
    assert.deepEqual(parsed.findings, []);
});

test('a scan as wide as the text, straightened by a degree, stays within the text\'s width', async () => {
    const { cropImage } = fakeTransformer();
    const { doc, parsed } = await convertWith(cropImage,
        p(picture('rId_scan', { spPr: xfrm({ rot: 60000 }) }).replace(/<wp:extent[^>]*>/, `<wp:extent cx="${450 * 12700}" cy="${600 * 12700}"/>`)),
        { media: { 'scan.png': PNG }, sectPr: '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417"/>' });
    const [image] = images(doc);
    // 453.6 points of text; the box around the turned scan is 460.4 by 607.8
    assert.deepEqual([image.width, image.height], ['454', '599']);
    assert.deepEqual(parsed.findings, []);
});

test('with no transformer, as outside a browser, a turned picture is embedded as stored at its extent and reported', async () => {
    const { doc, parsed } = await convertWith(undefined,
        p(r('Önce')) + p(r('Makbuz fotoğrafı') + picture('rId_photo', { spPr: xfrm({ rot: 5400000 }) })),
        { media: { 'photo.png': PNG } });
    assert.deepEqual(images(doc), [{ data: base64(PNG), width: '150', height: '75' }]);
    assert.deepEqual(notes(parsed, 'rotatedImages'), [{
        code: 'rotatedImages', count: 1, examples: ['Makbuz fotoğrafı'],
        occurrences: [{ example: 'Makbuz fotoğrafı', location: { kind: 'paragraph', paragraph: 2 } }]
    }]);

    const nullCropper = await convertWith(null, p(r('Ayna') + picture('rId_photo', { spPr: xfrm({ flipH: 1 }) })),
        { media: { 'photo.png': PNG } });
    assert.deepEqual(images(nullCropper.doc), [{ data: base64(PNG), width: '150', height: '75' }]);
    assert.deepEqual(codes(nullCropper.parsed), ['rotatedImages']);
});

test('a picture both cropped and turned that can\'t be transformed gets both notes', async () => {
    const { doc, parsed } = await convertWith(null,
        p(r('İkisi') + picture('rId_photo', { srcRect: '<a:srcRect b="25000"/>', spPr: xfrm({ rot: 10800000 }) })),
        { media: { 'photo.png': PNG } });
    assert.deepEqual(images(doc), [{ data: base64(PNG), width: '150', height: '75' }]);
    assert.deepEqual(codes(parsed), ['croppedImages', 'rotatedImages']);
});

test('a crop that pads outward is applied with the turn', async () => {
    const { calls, cropImage } = fakeTransformer();
    const { doc, parsed } = await convertWith(cropImage,
        p(r('Dolgu') + picture('rId_photo', { srcRect: '<a:srcRect l="-10000"/>', spPr: xfrm({ rot: 5400000 }) })),
        { media: { 'photo.png': PNG } });
    const crop = { left: -0.1, top: 0, right: 0, bottom: 0 };
    assert.deepEqual(calls.map(call => [call.crop, call.turn]), [[crop, turn(90)]]);
    assert.deepEqual(images(doc), [{ data: base64(transformed('PNG', crop, turn(90))), width: '75', height: '150' }]);
    assert.deepEqual(parsed.findings, []);
});

for (const [name, cropImage] of [
    ['throws', async () => { throw new Error('decode failed'); }],
    ['gives back another format', async () => transformed('JPEG', NO_CROP, turn(0))],
    ['gives back nothing', async () => new Uint8Array(0)]
]) {
    test(`a transformer that ${name} leaves the turned picture embedded as stored and reported, and the conversion goes on`, async () => {
        const { doc, parsed } = await convertWith(cropImage,
            p(r('Dekont') + picture('rId_scan', { spPr: xfrm({ rot: 5400000 }) })) + p(r('Sonraki')),
            { media: { 'scan.png': PNG } });
        assert.deepEqual(images(doc), [{ data: base64(PNG), width: '150', height: '75' }]);
        assert.deepEqual(codes(parsed), ['rotatedImages']);
        assert.deepEqual(where(parsed, 'rotatedImages'), [['Dekont', 1]]);
    });
}

test('a turned TIFF or EMF picture is embedded as stored and reported, never transformed', async () => {
    const { calls, cropImage } = fakeTransformer();
    const { doc, parsed } = await convertWith(cropImage,
        p(r('Faks') + picture('rId_fax', { spPr: xfrm({ rot: 5400000 }) })) +
        p(r('Çizim') + picture('rId_vector', { spPr: xfrm({ flipV: 1 }) })),
        { media: { 'fax.tif': TIFF, 'vector.emf': EMF } });
    assert.deepEqual(calls, []);
    assert.deepEqual(images(doc), [
        { data: base64(TIFF), width: '150', height: '75' },
        { data: base64(EMF), width: '150', height: '75' }
    ]);
    assert.deepEqual(codes(parsed), ['unsupportedImage', 'rotatedImages']);
    assert.deepEqual(where(parsed, 'rotatedImages'), [['Faks', 1], ['Çizim', 2]]);
});

test('a GIF turned a quarter turn and flipped is turned and written as PNG, with no rotatedImages or unsupportedImage note', async () => {
    const { calls, cropImage } = fakeTransformer();
    const GIF = Buffer.from('GIF89a\x01', 'latin1');
    const { doc, parsed } = await convertWith(cropImage,
        p(r('Kaşe') + picture('rId_stamp', { spPr: xfrm({ rot: 5400000, flipH: 1 }) })), { media: { 'stamp.gif': GIF } });
    assert.deepEqual(calls, [{ data: base64(GIF), format: 'GIF', crop: NO_CROP, turn: turn(90, true) }]);
    assert.deepEqual(images(doc), [{ data: base64(transformed('PNG', NO_CROP, turn(90, true))), width: '75', height: '150' }]);
    assert.deepEqual(parsed.findings, []);
});

test('a VML picture rotated or flipped in its style is turned; one at rotation 0 or 360 is kept, one that can\'t be read reported', async () => {
    const { calls, cropImage } = fakeTransformer();
    const { doc, parsed } = await convertWith(cropImage,
        p(r('Döndürülmüş') + vmlPicture('rId_photo', 'rotation:90')) +
        p(r('Aynalı') + vmlPicture('rId_photo', 'flip:x')) +
        p(r('Düz') + vmlPicture('rId_photo', 'rotation:0;flip:')) +
        p(r('Tam tur') + vmlPicture('rId_photo', 'rotation:360')) +
        p(r('Sabit nokta') + vmlPicture('rId_photo', 'rotation:5898240fd')) +
        p(r('Okunamayan') + vmlPicture('rId_photo', 'rotation:yan')),
        { media: { 'photo.png': PNG } });
    // The same turn is made once
    assert.deepEqual(calls.map(call => call.turn), [turn(90), turn(0, true)]);
    const turned = [base64(transformed('PNG', NO_CROP, turn(90))), '40', '120'];
    const plain = [base64(PNG), '120', '40'];
    assert.deepEqual(images(doc).map(image => [image.data, image.width, image.height]),
        [turned, [base64(transformed('PNG', NO_CROP, turn(0, true))), '120', '40'], plain, plain, turned, plain]);
    assert.deepEqual(codes(parsed), ['rotatedImages']);
    assert.deepEqual(where(parsed, 'rotatedImages'), [['Okunamayan', 6]]);
});

test('an unturned picture (a:xfrm without rot or flips, rot="0", flips "0", or an unreadable rot) is embedded byte for byte', async () => {
    const { calls, cropImage } = fakeTransformer();
    const { doc, parsed } = await convertWith(cropImage,
        p(picture('rId_photo', { spPr: xfrm() })) +
        p(picture('rId_photo', { spPr: xfrm({ rot: 0 }) })) +
        p(picture('rId_photo', { spPr: xfrm({ flipH: 0, flipV: 'false' }) })) +
        p(picture('rId_photo', { spPr: xfrm({ rot: 'ninety' }) })) +
        p(picture('rId_photo')),
        { media: { 'photo.png': PNG } });
    assert.deepEqual(calls, []);
    assert.deepEqual(images(doc), Array(5).fill({ data: base64(PNG), width: '150', height: '75' }));
    assert.deepEqual(parsed.findings, []);
});

test('only the picture\'s own a:xfrm turns it, not the anchor\'s or another shape\'s', async () => {
    const { calls, cropImage } = fakeTransformer();
    // A floating picture: wp:anchor has no rot of its own; wp:docPr's id isn't one
    const { doc, parsed } = await convertWith(cropImage,
        p(r('Yüzen') + picture('rId_photo', { anchor: true, spPr: xfrm({ rot: 10800000 }) })),
        { media: { 'photo.png': PNG } });
    assert.deepEqual(calls.map(call => call.turn), [turn(180)]);
    assert.deepEqual(images(doc).map(image => image.data), [base64(transformed('PNG', NO_CROP, turn(180)))]);
    assert.deepEqual(codes(parsed), ['floatingImages']);
});

test('each turn of one media part is applied once; turned pictures in a table cell and the header are transformed', async () => {
    const options = {
        media: { 'photo.png': PNG },
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1',
            inner: p(r('Büro') + picture('rIdLogo', { spPr: xfrm({ flipH: 1 }) })), rels: { rIdLogo: 'media/photo.png' } }]
    };
    const body = p(picture('rId_photo', { spPr: xfrm({ rot: 5400000 }) })) +
        tbl([p(r('Hücre')), p(r('Ekran') + picture('rId_photo', { spPr: xfrm({ rot: 5400000 }) }))]) +
        p(picture('rId_photo'));

    const { calls, cropImage } = fakeTransformer();
    const { doc, parsed } = await convertWith(cropImage, body, options);
    assert.deepEqual(calls.map(call => call.turn), [turn(0, true), turn(90)]);
    assert.deepEqual(images(doc).map(image => image.data), [
        base64(transformed('PNG', NO_CROP, turn(0, true))),
        base64(transformed('PNG', NO_CROP, turn(90))),
        base64(transformed('PNG', NO_CROP, turn(90))),
        base64(PNG)
    ]);
    assert.deepEqual(parsed.findings, []);

    const failed = await convertWith(undefined, body, options);
    const locations = notes(failed.parsed, 'rotatedImages')[0].occurrences.map(occurrence => occurrence.location);
    assert.deepEqual(locations, [
        { kind: 'header' },
        { kind: 'paragraph', paragraph: 1 },
        { kind: 'cell', table: 1, row: 1, cell: 2 }
    ]);
});

test('the turned picture writes no new element or attribute', async () => {
    const { cropImage } = fakeTransformer();
    const plainXml = (await convertWith(cropImage, p(picture('rId_photo')), { media: { 'photo.png': PNG } })).xml;
    const turnedXml = (await convertWith(cropImage, p(picture('rId_photo', { spPr: xfrm({ rot: 5400000 }) })),
        { media: { 'photo.png': PNG } })).xml;
    const shape = xml => xml.replace(/imageData="[^"]*"/g, 'imageData=""').replace(/(width|height)="\d+"/g, '$1=""');
    assert.equal(shape(turnedXml), shape(plainXml));
});
