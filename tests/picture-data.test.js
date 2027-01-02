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

const JFIF = segment(0xE0, Buffer.from([0x4A, 0x46, 0x49, 0x46, 0, 1, 1, 0, 0, 1, 0, 1, 0, 0]));
const text = value => Buffer.from(value, 'latin1');

test('a JPEG is embedded without its metadata and what follows its end, its picture data unchanged', async () => {
    const icc = segment(0xE2, text('ICC_PROFILE\0\x01\x01renk'));
    const adobe = segment(0xEE, text('Adobe\0\x64\0\0\0\0\x01'));
    // An EXIF block with a thumbnail, whose own end isn't the picture's
    const thumbnail = segment(0xE1, Buffer.concat([text('Exif\0\0'), tiff(6, true), text('GİZLİ yer'), jpeg(8, 8)]));
    const secret = [thumbnail, segment(0xE1, text('http://ns.adobe.com/xap/1.0/\0<x/>')), segment(0xE2, text('MPF\0II')),
        segment(0xE0, text('JFXX\0\x10')), segment(0xED, text('Photoshop 3.0\0')), segment(0xFE, text('yorum'))];
    // Two scans, with a restart marker and a stuffed 0xFF in the data, and a table between them
    const scan = (...data) => Buffer.concat([segment(0xDA, Buffer.alloc(10)), Buffer.from(data)]);
    const scans = between => [scan(1, 0xFF, 0, 2, 0xFF, 0xD0, 3), ...between, segment(0xC4, Buffer.alloc(20)), scan(4, 5), Buffer.from([0xFF, 0xD9])];
    const frame = segment(0xC2, Buffer.from([8, 0, 20, 0, 40, 3, 1, 0x11, 0, 2, 0x11, 0, 3, 0x11, 0]));
    const photo = (before, between, after) => Buffer.concat([Buffer.from([0xFF, 0xD8]), ...before, frame, ...scans(between), ...after]);
    const media = {
        'a.jpg': photo([JFIF, ...secret, icc, adobe], [segment(0xFE, text('ikinci yorum'))], [jpeg(9, 9), text('ek veri')]),
        'b.jpg': photo([JFIF, icc, adobe], [], [])
    };
    const { doc, parsed } = await convertBody(p(picture('rId_a')) + p(picture('rId_b')), { media });
    assert.deepEqual(images(doc).map(image => image.data), Array(2).fill(media['b.jpg'].toString('base64')));
    assert.deepEqual(codes(parsed), []);
});

test('a photo\'s EXIF data goes, its orientation, which Word ignores, included; a picture without metadata is the very same bytes', () => {
    const withoutMetadata = inPage('withoutMetadata');
    const photo = new Uint8Array(jpeg(40, 20, { before: [exif(6, true)] }));
    assert.equal(Buffer.from(withoutMetadata(photo, 'JPEG')).toString('hex'), jpeg(40, 20, { before: [JFIF] }).toString('hex'));
    for (const [bytes, format] of [[jpeg(40, 20, { before: [JFIF] }), 'JPEG'], [jpeg(40, 20, { components: 4 }), 'JPEG (CMYK)'], [png(4, 4), 'PNG']]) {
        const input = new Uint8Array(bytes);
        assert.equal(withoutMetadata(input, format), input);
    }
});

test('a JPEG whose EXIF data alone says how its colors are stored gets a JFIF segment that says so', () => {
    const withoutMetadata = inPage('withoutMetadata');
    const cleaned = bytes => Buffer.from(withoutMetadata(new Uint8Array(bytes), 'JPEG')).toString('hex');
    const adobe = segment(0xEE, text('Adobe\0\x64\0\0\0\0\x01'));
    const comment = segment(0xFE, text('yorum'));
    const named = bytes => {
        const copy = Buffer.from(bytes);
        const frame = copy.indexOf(Buffer.from([0xFF, 0xC0]));
        [...'RGB'].forEach((letter, i) => copy.write(letter, frame + 10 + 3 * i, 'latin1'));
        return copy;
    };
    const photo = (before, components = 3) => jpeg(40, 20, { before, components });
    for (const [before, after] of [
        [photo([comment, exif(1, true), comment]), photo([JFIF])],
        [photo([exif(1, true), JFIF]), photo([JFIF])],
        [photo([exif(1, true), adobe]), photo([adobe])],
        [photo([exif(1, true)], 1), photo([], 1)],
        [photo([comment]), photo([])],
        [named(photo([exif(1, true)])), named(photo([]))]
    ]) assert.equal(cleaned(before), after.toString('hex'));
});

test('a JFIF segment keeps its density but not its thumbnail', () => {
    const start = text('JFIF\0\x01\x02\x01\0\x96\0\x96');
    const before = jpeg(40, 20, { before: [segment(0xE0, Buffer.concat([start, Buffer.from([2, 2]), Buffer.alloc(12, 0x47)]))] });
    const after = jpeg(40, 20, { before: [segment(0xE0, Buffer.concat([start, Buffer.alloc(2)]))] });
    assert.equal(Buffer.from(inPage('withoutMetadata')(new Uint8Array(before), 'JPEG')).toString('hex'), after.toString('hex'));
});

test('a PNG is embedded without its text, EXIF data, other programs\' chunks and what follows its end', async () => {
    const shown = [chunk('gAMA', Buffer.from([0, 0, 0xB1, 0x8F])), chunk('pHYs', Buffer.alloc(9, 1)), chunk('tRNS', Buffer.alloc(2))];
    const secret = [chunk('tEXt', text('Author\0GİZLİ')), chunk('zTXt', text('a\0\0')), chunk('iTXt', text('XML\0')), chunk('eXIf', tiff(1, true)),
        chunk('tIME', Buffer.alloc(7)), chunk('prVW', Buffer.alloc(30))];
    const media = { 'a.png': Buffer.concat([png(6, 4, ...secret, ...shown), text('ek veri')]), 'b.png': png(6, 4, ...shown) };
    const { doc, parsed } = await convertBody(p(picture('rId_a')) + p(picture('rId_b')), { media });
    assert.deepEqual(images(doc).map(image => image.data), Array(2).fill(media['b.png'].toString('base64')));
    assert.deepEqual(codes(parsed), []);
});

test('a picture cut short loses the metadata that can be read; one that can\'t be read as far as its data stays as it is', () => {
    const withoutMetadata = inPage('withoutMetadata');
    const cleaned = (bytes, format) => Buffer.from(withoutMetadata(new Uint8Array(bytes), format)).toString('hex');
    const comment = segment(0xFE, text('yorum'));
    assert.equal(cleaned(jpeg(40, 20, { before: [comment] }).subarray(0, -90), 'JPEG'), jpeg(40, 20).subarray(0, -90).toString('hex'));
    assert.equal(cleaned(png(4, 4, chunk('tEXt', text('a\0b'))).subarray(0, -12), 'PNG'), png(4, 4).subarray(0, -12).toString('hex'));
    for (const [bytes, format] of [[jpeg(40, 20, { before: [comment] }).subarray(0, 40), 'JPEG'], [png(4, 4, chunk('tEXt', text('a\0b'))).subarray(0, 50), 'PNG'],
        [text('GIF89a yorum'), 'GIF']]) assert.equal(cleaned(bytes, format), bytes.toString('hex'), format);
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

test('a PNG or JPEG cut short is written and reported where it is; one with bytes after its end is written without them', async () => {
    const wholePng = png(60, 40);
    const wholeJpeg = jpeg(60, 40);
    const media = {
        'png1.png': wholePng.subarray(0, wholePng.length - 12), 'png2.png': Buffer.concat([wholePng, Buffer.from('ek veri')]),
        'jpg1.jpg': wholeJpeg.subarray(0, wholeJpeg.length - 90), 'jpg2.jpg': Buffer.concat([wholeJpeg, Buffer.alloc(9)]),
        'jpg3.jpg': jpeg(60, 40, { before: [segment(0xE1, Buffer.alloc(500))] }).subarray(0, 300)
    };
    const { doc, parsed } = await convertBody(['png1', 'png2', 'jpg1', 'jpg2', 'jpg3'].map(name => p(r(`Ek ${name}`) + picture(`rId_${name}`))).join(''), { media });
    assert.deepEqual(images(doc).map(image => image.data), Object.keys(media).sort((a, b) => b[0].localeCompare(a[0]) || a.localeCompare(b))
        .map(name => ({ 'png2.png': wholePng, 'jpg2.jpg': wholeJpeg }[name] || media[name]).toString('base64')));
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

/**
 * A PNG whose rows, given as bytes, are filtered with one filter after the other
 * @param {{width: number, height: number, depth?: number, type: number, interlaced?: boolean, step: number, before?: Array<Buffer>}} options
 * @param {Array<Array<number[]>>} passes - Each pass's rows
 */
function filteredPng({ width, height, depth = 8, type, interlaced = false, step, before = [] }, passes) {
    const header = Buffer.alloc(13);
    header.writeUInt32BE(width, 0);
    header.writeUInt32BE(height, 4);
    header.set([depth, type, 0, 0, interlaced ? 1 : 0], 8);
    const predict = [() => 0, a => a, (a, b) => b, (a, b) => (a + b) >> 1, (a, b, c) => {
        const [pa, pb, pc] = [a, b, c].map(value => Math.abs(a + b - c - value));
        return pa <= pb && pa <= pc ? a : pb <= pc ? b : c;
    }];
    const rows = passes.flatMap(pass => pass.map((row, y) => {
        const above = y > 0 ? pass[y - 1] : row.map(() => 0);
        const at = (from, x) => (x >= step ? from[x - step] : 0);
        return [y % 5, ...row.map((value, x) => (value - predict[y % 5](at(row, x), above[x], at(above, x))) & 255)];
    }));
    return Buffer.concat([Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]), chunk('IHDR', header), ...before,
        chunk('IDAT', zlib.deflateSync(Buffer.from(rows.flat()))), chunk('IEND', Buffer.alloc(0))]);
}

test('what was erased to transparency in a PNG is not in the UDF, and every other pixel is as it was', async () => {
    const range = count => [...Array(count).keys()];
    // Every third pixel is erased, every fourth half transparent; each has a color of its own
    const alpha = (x, y) => ((x + y) % 3 === 0 ? 0 : (x + y) % 4 === 0 ? 128 : 255);
    const color = (x, y) => [x * 20, y * 30, (x * y) % 256];
    const pixels = erased => range(8).map(y => range(9).flatMap(x => (erased && alpha(x, y) === 0 ? [0, 0, 0, 0] : [...color(x, y), alpha(x, y)])));
    const density = chunk('pHYs', Buffer.from([0, 0, 0x0B, 0x13, 0, 0, 0x0B, 0x13, 1]));
    const options = { width: 9, height: 8, type: 6, step: 4, before: [density] };

    const clean = filteredPng(options, [pixels(true)]);
    const cleaned = await embedded(filteredPng(options, [pixels(false)]));
    assert.deepEqual(pngRows(cleaned), pngRows(clean), 'filters, pixels');
    assert.ok(cleaned.includes(density));
    // Nothing to take out: byte for byte
    assert.deepEqual(await embedded(clean), clean);

    // Two bytes a channel; gray with alpha; the seven passes of an interlaced picture
    const deep = value => range(8).map(y => range(9).flatMap(x => (alpha(x, y) ? [1, 2, 3, 4, 5, 6, 0, 1] : value(x))));
    assert.deepEqual(pngRows(await embedded(filteredPng({ width: 9, height: 8, depth: 16, type: 6, step: 8 }, [deep(x => [x, 0, 0, 0, 0, x, 0, 0])]))),
        pngRows(filteredPng({ width: 9, height: 8, depth: 16, type: 6, step: 8 }, [deep(() => Array(8).fill(0))])));
    const gray = value => range(8).map(y => range(9).flatMap(x => (alpha(x, y) ? [x, 255] : [value(x), 0])));
    assert.deepEqual(pngRows(await embedded(filteredPng({ width: 9, height: 8, type: 4, step: 2 }, [gray(x => x)]))),
        pngRows(filteredPng({ width: 9, height: 8, type: 4, step: 2 }, [gray(() => 0)])));
    const passes = erased => [[0, 0, 8, 8], [4, 0, 8, 8], [0, 4, 4, 8], [2, 0, 4, 4], [0, 2, 2, 4], [1, 0, 2, 2], [0, 1, 1, 2]]
        .map(([left, top, across, down]) => range(8).filter(y => y >= top && (y - top) % down === 0)
            .map(y => range(9).filter(x => x >= left && (x - left) % across === 0).flatMap(x => pixels(erased)[y].slice(x * 4, x * 4 + 4))));
    assert.deepEqual(pngRows(await embedded(filteredPng({ ...options, interlaced: true }, passes(false)))),
        pngRows(filteredPng({ ...options, interlaced: true }, passes(true))));

    // A palette of four with two transparent colors, four pixels a byte
    const palette = [chunk('PLTE', Buffer.from([0, 0, 0, 255, 0, 0, 0, 255, 0, 0, 0, 255])), chunk('tRNS', Buffer.from([255, 0, 0]))];
    const indexed = { width: 4, height: 2, depth: 2, type: 3, step: 1, before: palette };
    assert.deepEqual(pngRows(await embedded(filteredPng(indexed, [[[0b00011011], [0b10010011]]]))),
        pngRows(filteredPng(indexed, [[[0b00010111], [0b01010011]]])));
    // An opaque picture and one that ends too soon aren't touched
    const opaque = filteredPng({ width: 9, height: 8, type: 2, step: 3 }, [range(8).map(y => range(9).flatMap(x => color(x, y)))]);
    assert.deepEqual(await embedded(opaque), opaque);
    const short = filteredPng({ ...options, height: 20 }, [pixels(false)]);
    assert.deepEqual(await embedded(short), short);

    async function embedded(bytes) {
        const { doc } = await convertBody(p(picture('rId_scan')), { media: { 'scan.png': bytes } });
        return Buffer.from(images(doc)[0].data, 'base64');
    }
    /** Each row's filter and bytes, as stored, and that the checksums are right */
    function pngRows(bytes) {
        const parts = [];
        for (let at = 8; at < bytes.length;) {
            const end = at + 12 + bytes.readUInt32BE(at);
            if (zlib.crc32) assert.equal(bytes.readUInt32BE(end - 4), zlib.crc32(bytes.subarray(at + 4, end - 4)));
            if (bytes.toString('latin1', at + 4, at + 8) === 'IDAT') parts.push(bytes.subarray(at + 8, end - 4));
            at = end;
        }
        return [...zlib.inflateSync(Buffer.concat(parts))];
    }
});
