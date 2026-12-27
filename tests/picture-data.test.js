const { test } = require('node:test');
const assert = require('node:assert/strict');
const zlib = require('node:zlib');
const { loadConverter, buildDocx, convertBody } = require('./helpers');

// What a picture's own bytes say: the EXIF orientation of phone photos (which Word ignores), JPEGs in
// print colors, files cut short, and the pixel size, which stands in for a size the document doesn't
// give. The pictures are built here, byte by byte.

const p = inner => `<w:p>${inner}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const plain = value => JSON.parse(JSON.stringify(value));
const codes = parsed => plain(parsed.findings).map(finding => finding.code);
const images = doc => [...doc.querySelectorAll('elements image')].map(image => ({
    data: image.getAttribute('imageData'), width: image.getAttribute('width'), height: image.getAttribute('height')
}));
const sizes = doc => images(doc).map(({ width, height }) => `${width}x${height}`);

/** A picture whose w:drawing has the given wp:extent and shape properties */
const picture = (rId, extent = '<wp:extent cx="1524000" cy="1016000"/>', { ext = '', srcRect = '' } = {}) =>
    `<w:r><w:drawing><wp:inline>${extent}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic><pic:blipFill><a:blip r:embed="${rId}"/>${srcRect}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr>${ext ? `<a:xfrm><a:off x="0" y="0"/>${ext}</a:xfrm>` : ''}</pic:spPr></pic:pic>` +
    '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';

const chunk = (type, data) => {
    const bytes = Buffer.alloc(12 + data.length);
    bytes.writeUInt32BE(data.length, 0);
    bytes.write(type, 4, 'latin1');
    data.copy(bytes, 8);
    bytes.writeUInt32BE(zlib.crc32 ? zlib.crc32(bytes.subarray(4, 8 + data.length)) : 0, 8 + data.length);
    return bytes;
};
/** A gray PNG of the given size, with more chunks before its picture data */
function png(width, height, ...chunks) {
    const header = Buffer.alloc(13);
    header.writeUInt32BE(width, 0);
    header.writeUInt32BE(height, 4);
    header[8] = 8;
    return Buffer.concat([Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]), chunk('IHDR', header), ...chunks,
        chunk('IDAT', zlib.deflateSync(Buffer.alloc((width + 1) * height))), chunk('IEND', Buffer.alloc(0))]);
}

const segment = (marker, data) => Buffer.concat([Buffer.from([0xFF, marker, (data.length + 2) >> 8, (data.length + 2) & 0xFF]), data]);
/** The markers of a JPEG with the given number of color components, whose picture data is a stand-in */
function jpeg(width, height, { components = 3, before = [] } = {}) {
    const frame = Buffer.alloc(6 + components * 3);
    frame[0] = 8;
    frame.writeUInt16BE(height, 1);
    frame.writeUInt16BE(width, 3);
    frame[5] = components;
    return Buffer.concat([Buffer.from([0xFF, 0xD8]), ...before, segment(0xDB, Buffer.alloc(65)), segment(0xC0, frame),
        segment(0xDA, Buffer.alloc(4 + components * 2)), Buffer.alloc(200, 0x55), Buffer.from([0xFF, 0xD9])]);
}

/** EXIF data (a TIFF header and one directory) whose orientation tag has the given value */
function tiff(orientation, littleEndian) {
    const bytes = Buffer.alloc(8 + 2 + 2 * 12 + 4);
    const write16 = (value, at) => (littleEndian ? bytes.writeUInt16LE(value, at) : bytes.writeUInt16BE(value, at));
    const write32 = (value, at) => (littleEndian ? bytes.writeUInt32LE(value, at) : bytes.writeUInt32BE(value, at));
    bytes.write(littleEndian ? 'II' : 'MM', 0, 'latin1');
    write16(42, 2);
    write32(8, 4);
    write16(2, 8);
    // An unrelated tag, then the orientation (0x0112)
    [[0x0100, 6], [0x0112, orientation]].forEach(([tag, value], i) => {
        write16(tag, 10 + i * 12);
        write16(3, 12 + i * 12);
        write32(1, 14 + i * 12);
        write16(value, 18 + i * 12);
    });
    return bytes;
}
const exif = (orientation, littleEndian) => segment(0xE1, Buffer.concat([Buffer.from('Exif\0\0', 'latin1'), tiff(orientation, littleEndian)]));

/** A function of the converter's scripts by its name */
const inPage = name => loadConverter().DocxParser.constructor(`return ${name};`)();

test('the EXIF orientation a browser would turn a decoded picture by is taken out, and nothing else changes', () => {
    const withoutOrientation = inPage('withoutOrientation');
    const same = (bytes, format, expected, name) =>
        assert.equal(Buffer.from(withoutOrientation(new Uint8Array(bytes), format)).toString('hex'), expected.toString('hex'), name);
    for (const littleEndian of [true, false]) {
        const turned = jpeg(40, 20, { before: [exif(6, littleEndian)] });
        const original = turned.toString('hex');
        same(turned, 'JPEG', jpeg(40, 20, { before: [exif(1, littleEndian)] }), `JPEG, little endian: ${littleEndian}`);
        assert.equal(turned.toString('hex'), original, 'the stored picture isn\'t touched');
        const webp = value => {
            const data = tiff(value, littleEndian);
            const header = Buffer.from('RIFF\0\0\0\0WEBPEXIF\0\0\0\0', 'latin1');
            header.writeUInt32LE(data.length, 16);
            return Buffer.concat([header, data]);
        };
        same(webp(8), 'WebP', webp(1), 'WebP');
    }
    same(png(4, 4, chunk('eXIf', tiff(6, false))), 'PNG', png(4, 4), 'PNG');

    // Already upright, no EXIF, or EXIF that can't be read: the very same bytes
    const cut = exif(6, true);
    cut.writeUInt32LE(5000, 4 + 6 + 4);
    for (const bytes of [jpeg(40, 20, { before: [exif(1, true)] }), jpeg(40, 20), jpeg(40, 20, { before: [cut] }), jpeg(40, 20, { before: [exif(6, true)] }).subarray(0, 30)]) {
        const input = new Uint8Array(bytes);
        assert.equal(withoutOrientation(input, 'JPEG'), input);
    }
});

test('a photo with an EXIF orientation that nothing in Word changes is written byte for byte', async () => {
    const photo = jpeg(40, 20, { before: [exif(6, true)] });
    const { doc, parsed } = await convertBody(p(picture('rId_photo')), { media: { 'photo.jpg': photo } });
    assert.deepEqual(images(doc).map(image => image.data), [photo.toString('base64')]);
    assert.deepEqual(codes(parsed), []);
});

test('a CMYK JPEG goes through the canvas and is written as an ordinary JPEG; where it can\'t, it is reported', async () => {
    const { DocxParser } = loadConverter();
    const cmyk = jpeg(40, 20, { components: 4 });
    const rgb = jpeg(40, 20);
    const docx = await buildDocx(p(r('Logo') + picture('rId_logo')) + p(r('Foto') + picture('rId_photo')), { media: { 'logo.jpg': cmyk, 'photo.jpg': rgb } });

    const parser = new DocxParser();
    const formats = [];
    parser.cropImage = async (bytes, format) => { formats.push(format); return new Uint8Array(rgb); };
    const parsed = await parser.parse(docx);
    assert.deepEqual(formats, ['JPEG (CMYK)']);
    assert.deepEqual(plain(parsed.elements).map(({ runs }) => runs.find(run => run.type === 'image').data), [rgb.toString('base64'), rgb.toString('base64')]);
    assert.deepEqual(codes(parsed), []);

    const unconverted = await new DocxParser().parse(docx);
    assert.equal(plain(unconverted.elements[0].runs).find(run => run.type === 'image').data, cmyk.toString('base64'));
    assert.deepEqual(plain(unconverted.findings).map(({ code, examples }) => [code, examples]), [['unsupportedImage', ['JPEG (CMYK)']]]);
});

test('a PNG or JPEG cut short is written and reported where it is; one with bytes after its end isn\'t', async () => {
    const wholePng = png(60, 40);
    const wholeJpeg = jpeg(60, 40);
    const media = {
        'png1.png': wholePng.subarray(0, wholePng.length - 12), 'png2.png': Buffer.concat([wholePng, Buffer.from('ek veri')]),
        'jpg1.jpg': wholeJpeg.subarray(0, wholeJpeg.length - 90), 'jpg2.jpg': Buffer.concat([wholeJpeg, Buffer.alloc(9)]),
        'jpg3.jpg': jpeg(60, 40, { before: [segment(0xE1, Buffer.alloc(500))] }).subarray(0, 300)
    };
    const { doc, parsed } = await convertBody(['png1', 'png2', 'jpg1', 'jpg2', 'jpg3'].map(name => p(r(`Ek ${name}`) + picture(`rId_${name}`))).join(''), { media });
    assert.deepEqual(images(doc).map(image => image.data), Object.keys(media).sort((a, b) => b[0].localeCompare(a[0]) || a.localeCompare(b))
        .map(name => media[name].toString('base64')));
    const [finding] = plain(parsed.findings);
    assert.equal(parsed.findings.length, 1);
    assert.equal(finding.code, 'damagedImage');
    assert.deepEqual(finding.occurrences.map(({ example, location }) => [example, location.paragraph]), [['Ek png1', 1], ['Ek jpg1', 3], ['Ek jpg3', 5]]);
});

test('a picture\'s size is never 0, negative or unreadable: a thin one is 1 point, others take their own size', async () => {
    const extent = (cx, cy) => `<wp:extent cx="${cx}" cy="${cy}"/>`;
    const own = '<a:ext cx="1016000" cy="508000"/>';
    // 60 by 40 pixels: 45 by 30 points at 96 pixels an inch
    const cases = [
        ['thin', extent(5715000, 5080), '', '450x1', false],
        ['missing, with its own size', '', own, '80x40', false],
        ['negative, with its own size', extent(-1524000, -1016000), own, '80x40', false],
        ['zero, with its own size', extent(0, 1016000), own, '80x40', true],
        ['both zero', extent(0, 0), '', '1x1', true],
        ['missing', '', '', '45x30', true],
        ['not a number', extent('abc', 'NaN'), '', '45x30', true],
        ['absurd', extent('9999999999999', '9999999999999'), '', '45x30', true],
        ['one side', extent(1524000, 'x'), '', '120x80', true]
    ];
    for (const [name, wpExtent, ext, expected, reported] of cases) {
        const { doc, parsed } = await convertBody(p(r('Ek') + picture('rId_scan', wpExtent, { ext })), { media: { 'scan.png': png(60, 40) } });
        assert.deepEqual(sizes(doc), [expected], name);
        assert.deepEqual(codes(parsed), reported ? ['damagedImage'] : [], name);
    }
});

test('a crop of less than half a pixel, inward or outward, leaves the picture byte for byte', async () => {
    const scan = png(60, 40);
    const { doc, parsed } = await convertBody(p(picture('rId_scan', undefined, { srcRect: '<a:srcRect l="-30" t="20" r="-500" b="600"/>' })) +
        p(picture('rId_scan', undefined, { srcRect: '<a:srcRect l="-2000"/>' })), { media: { 'scan.png': scan } });
    assert.deepEqual(images(doc).map(image => image.data), Array(2).fill(scan.toString('base64')));
    // The second is more than a pixel, which only a browser can apply
    assert.deepEqual(plain(parsed.findings).map(({ code, count }) => [code, count]), [['croppedImages', 1]]);
});

test('a picture stored only as SVG is written and named, not reported as missing; its PNG comes first', async () => {
    const svg = Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"/>');
    const withSvg = embed => picture('X').replace('<a:blip r:embed="X"/>', `<a:blip${embed ? ` r:embed="${embed}"` : ''}><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">` +
        '<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId_logo"/></a:ext></a:extLst></a:blip>');
    const media = { 'logo.svg': svg, 'scan.png': png(4, 4) };
    const only = await convertBody(p(r('Logo') + withSvg('')), { media });
    assert.deepEqual(images(only.doc).map(image => image.data), [svg.toString('base64')]);
    assert.deepEqual(plain(only.parsed.findings).map(({ code, examples }) => [code, examples]), [['unsupportedImage', ['SVG']]]);

    const both = await convertBody(p(r('Logo') + withSvg('rId_scan')), { media });
    assert.deepEqual(images(both.doc).map(image => image.data), [media['scan.png'].toString('base64')]);
    assert.deepEqual(codes(both.parsed), []);
});
