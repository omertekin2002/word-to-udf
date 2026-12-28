const { test } = require('node:test');
const assert = require('node:assert/strict');
const zlib = require('node:zlib');
const { convertBody } = require('./helpers');

// Text Word hides without marking it hidden. A box, picture or text box drawn over a line: the UDF can't put anything
// over text, so what it covered can be read, and a coveredText note says so. Text in the color of what is behind it: it
// stays unseen in the UDF, also where the shading behind it can't be written, and is a sameColorText note.
// Words too small to be seen are written in their size, with a tinyText note. None of the notes quotes the text.

const EMU = 12700;
const p = (inner, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inner}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const color = val => `<w:color w:val="${val}"/>`;
const shd = fill => `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
const solid = (val, alpha = '') => `<a:solidFill><a:srgbClr val="${val}">${alpha}</a:srgbClr></a:solidFill>`;
const NO_LINE = '<a:ln><a:noFill/></a:ln>';
const LONG = 'Davacı vekili olarak duruşma gününün taraflara bildirilmesini ve tanıkların dinlenmesini talep ederiz. ';

/** A drawing of width x height points at x, y from its column and paragraph (or what from says), in front of the text */
const anchored = (graphic, { x = 0, y = 0, width = 280, height = 18, behind = 0, wrap = '<wp:wrapNone/>', from = ['column', 'paragraph'], depth = 5, inCell = 1 } = {}) =>
    `<w:r><w:drawing><wp:anchor simplePos="0" relativeHeight="${depth}" behindDoc="${behind}" locked="0" layoutInCell="${inCell}" allowOverlap="1">` +
    `<wp:positionH relativeFrom="${from[0]}"><wp:posOffset>${x * EMU}</wp:posOffset></wp:positionH>` +
    `<wp:positionV relativeFrom="${from[1]}"><wp:posOffset>${y * EMU}</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${width * EMU}" cy="${height * EMU}"/>${wrap}<wp:docPr id="1" name="Nesne"/><a:graphic>${graphic}</a:graphic></wp:anchor></w:drawing></w:r>`;
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const wsp = (fill, { text = null, prst = 'rect', line = NO_LINE, xfrm = '' } = {}) => `<wps:wsp><wps:spPr>${xfrm}<a:prstGeom prst="${prst}"/>${fill}${line}</wps:spPr>` +
    `${text === null ? '' : `<wps:txbx><w:txbxContent>${p(text)}</w:txbxContent></wps:txbx>`}</wps:wsp>`;
const box = (fill, options = {}) => anchored(`<a:graphicData uri="${WPS}">${wsp(fill, options)}</a:graphicData>`, options);
const PICTURE = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const picture = (options = {}, effect = '') => anchored(`<a:graphicData uri="${PICTURE}"><pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="Resim"/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="rId_image1">${effect}</a:blip></pic:blipFill><pic:spPr/></pic:pic></a:graphicData>`, options);
const vml = (style, attributes = '', inner = '') => '<w:r><w:pict><v:rect style="position:absolute;margin-left:0;margin-top:0;width:280pt;height:18pt;' +
    `${style}" stroked="f" ${attributes}>${inner}</v:rect></w:pict></w:r>`;

/** A 20 x 10 PNG with alpha, whose pixel alphas alphaOf gives, every row filtered with filter */
function png(alphaOf, filter = 0) {
    const chunk = (type, data) => {
        const length = Buffer.alloc(4);
        length.writeUInt32BE(data.length);
        const body = Buffer.concat([Buffer.from(type, 'latin1'), data]);
        const crc = Buffer.alloc(4);
        crc.writeUInt32BE(zlib.crc32(body));
        return Buffer.concat([length, body, crc]);
    };
    const rows = [];
    for (let y = 0; y < 10; y++) {
        const row = [...Array(20).keys()].flatMap(x => [200, 200, 200, alphaOf(x, y)]);
        // Filter 1: each byte less the one a pixel before it
        rows.push(filter, ...row.map((value, i) => (filter === 1 && i >= 4 ? (value - row[i - 4]) & 255 : value)));
    }
    const header = Buffer.from([0, 0, 0, 20, 0, 0, 0, 10, 8, 6, 0, 0, 0]);
    return Buffer.concat([Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]), chunk('IHDR', header),
        chunk('IDAT', zlib.deflateSync(Buffer.from(rows))), chunk('IEND', Buffer.alloc(0))]);
}

const plain = value => JSON.parse(JSON.stringify(value));
const found = (parsed, code) => plain(parsed.findings).find(finding => finding.code === code);
const covers = async (body, options) => {
    const { parsed } = await convertBody(body, options);
    const finding = found(parsed, 'coveredText');
    return finding ? finding.count : 0;
};
const NAME = r('Davalının adı Rıfkı Uydurmaz olarak geçmektedir');
const around = body => p(r('Birinci satır.')) + body + p(r('Son satır.'));
const table = cells => `<w:tbl><w:tblGrid>${cells.map(() => '<w:gridCol w:w="4500"/>').join('')}</w:tblGrid><w:tr>` +
    `${cells.map(([content, tcPr = '']) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/>${tcPr}</w:tcPr>${content}</w:tc>`).join('')}</w:tr></w:tbl>`;

test('a shape, empty text box or picture over a line is reported where it is, without quoting the line', async () => {
    const cases = {
        'black shape': box(solid('000000')),
        'white shape': box(solid('FFFFFF')),
        'empty white text box': box(solid('FFFFFF'), { text: '' }),
        'text box with other words': box(solid('FFFFFF'), { text: r('Adı gizlidir') }),
        'shape filled by its style': anchored(`<a:graphicData uri="${WPS}"><wps:wsp><wps:spPr/><wps:style><a:lnRef idx="0"/><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>` +
            '</wps:style></wps:wsp></a:graphicData>'),
        'thick line': box('', { prst: 'line', height: 0, y: 8, line: `<a:ln w="${14 * EMU}">${solid('000000')}</a:ln>` }),
        'VML shape': vml('z-index:5', 'fillcolor="black"'),
        'VML shape in its default white': vml('')
    };
    for (const [name, cover] of Object.entries(cases)) {
        const { content, parsed } = await convertBody(around(p(cover + NAME)));
        assert.ok(content.includes('Rıfkı Uydurmaz'), name);
        assert.deepEqual(found(parsed, 'coveredText'), { code: 'coveredText', count: 1, examples: [],
            occurrences: [{ example: '', location: { kind: 'paragraph', paragraph: 2 } }] }, name);
    }
});

test('a shape is found over text it isn\'t anchored in: a neighbour, a line further down, or anywhere by the page', async () => {
    assert.equal(await covers(p(box(solid('FFFFFF'), { text: '', y: 14 }) + r('Birinci satır.')) + p(NAME)), 1, 'the next paragraph');
    assert.equal(await covers(p(r('Birinci satır.')) + p(NAME) + p(box(solid('000000'), { y: -14 }))), 1, 'the one before');
    assert.equal(await covers(p(box(solid('000000'), { y: 42, height: 12 }) + r(LONG.repeat(6)))), 1, 'a line of a long paragraph');
    const pageLeft = 100;
    const lines = p(NAME).repeat(10);
    assert.equal(await covers(p(box(solid('000000'), { from: ['page', 'margin'], x: pageLeft, y: 60 })) + lines), 1, 'by the page');
    assert.equal(await covers(p(box(solid('000000'), { from: ['page', 'margin'], x: pageLeft, y: 500 })) + lines), 0, 'where the page is empty');
});

test('a shape in a table cell is placed by the cell', async () => {
    const cell = options => table([[p(r('Ad'))], [p(box(solid('000000'), { width: 100, ...options }) + r('Rıfkı Uydurmaz'))]]);
    assert.equal(await covers(cell()), 1);
    assert.equal(await covers(cell({ x: 120 })), 0, 'beside the name');
});

test('a member of a group, and a VML group, cover text where they stand', async () => {
    const GROUP = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
    const place = (x, y, cx, cy, more = '') => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/>${more}</a:xfrm>`;
    const group = x => anchored(`<a:graphicData uri="${GROUP}"><wpg:wgp xmlns:wpg="${GROUP}"><wpg:grpSpPr>` +
        `${place(0, 0, 400 * EMU, 20 * EMU, '<a:chOff x="1000" y="0"/><a:chExt cx="4000" cy="200"/>')}</wpg:grpSpPr>` +
        `${wsp(solid('000000'), { xfrm: place(1000 + x, 0, 1000, 200) })}</wpg:wgp></a:graphicData>`, { width: 400, height: 20 });
    assert.equal(await covers(p(group(0) + r('Rıfkı Uydurmaz'))), 1);
    assert.equal(await covers(p(group(3000) + r('Rıfkı Uydurmaz'))), 0, 'the member is far to the right');

    const old = left => '<w:r><w:pict><v:group style="position:absolute;margin-left:0;margin-top:0;width:400pt;height:20pt" coordorigin="1000,0" coordsize="4000,200">' +
        `<v:rect style="position:absolute;left:${left};top:0;width:1000;height:200" fillcolor="black"/></v:group></w:pict></w:r>`;
    assert.equal(await covers(p(old(1000) + r('Rıfkı Uydurmaz'))), 1);
    assert.equal(await covers(p(old(4000) + r('Rıfkı Uydurmaz'))), 0);
});

test('a shape over the text of a text box, or over the header, is reported', async () => {
    const under = box('<a:noFill/>', { text: NAME, y: 30, depth: 1 });
    assert.equal(await covers(p(under + box(solid('000000'), { y: 32, depth: 9 }))), 1);
    assert.equal(await covers(p(under.replace('relativeHeight="1"', 'relativeHeight="20"') + box(solid('000000'), { y: 32, depth: 9 }))), 0, 'behind the text box');
    const wrapped = { text: NAME, height: 30, depth: 0, wrap: '<wp:wrapSquare wrapText="bothSides"/>' };
    assert.equal(await covers(p(box(solid('FFFFFF'), wrapped) + box(solid('000000'), { y: 2, depth: 0 }))), 1, 'as high as the text box, and after it');
    assert.equal(await covers(p(box(solid('000000'), { y: 2, depth: 0 }) + box(solid('FFFFFF'), wrapped))), 0, 'as high, and before it');

    const parts = inner => ({ parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner }],
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708"/>' });
    const { parsed } = await convertBody(p(r('Metin')), parts(p(box(solid('000000')) + NAME)));
    assert.deepEqual(found(parsed, 'coveredText').occurrences, [{ example: '', location: { kind: 'header' } }]);
    assert.equal(await covers(p(box(solid('FFFFFF'), { from: ['page', 'page'], x: 60, y: 34 }) + r('Metin')), parts(p(NAME))), 1, 'from the body');
});

test('a shape in a paragraph joined to the next one counts there', async () => {
    const hidden = '<w:rPr><w:vanish/></w:rPr>';
    assert.equal(await covers(p(box(solid('000000')), hidden) + p(NAME)), 1);
    assert.equal(await covers(p(box(solid('000000')) + r('Sayın '), hidden) + p(NAME)), 1);
});

test('a drawing text wraps around, behind it, seen through, or beside it covers nothing', async () => {
    const cases = {
        'behind the text': box(solid('000000'), { behind: 1 }),
        'square wrap': box(solid('000000'), { wrap: '<wp:wrapSquare wrapText="bothSides"/>' }),
        'top and bottom wrap': box(solid('000000'), { wrap: '<wp:wrapTopAndBottom/>' }),
        'no fill': box('<a:noFill/>', { line: `<a:ln w="9525">${solid('FF0000')}</a:ln>` }),
        'highlighter': box(solid('FFFF00', '<a:alpha val="40000"/>')),
        'thin line under the text': box('', { prst: 'line', height: 0, y: 14, line: `<a:ln w="9525">${solid('000000')}</a:ln>` }),
        'to the right of the text': box(solid('FFFFFF'), { x: 330, width: 100, text: r('Kaşe') }),
        'below the text': box(solid('FFFFFF'), { y: 200, text: r('Kaşe') }),
        'VML behind the text': vml('z-index:-5', 'fillcolor="black"'),
        'VML without a fill': vml('', 'filled="f"'),
        'VML seen through': vml('', 'fillcolor="yellow"', '<v:fill opacity="26214f"/>'),
        'VML with a wrap': vml('', 'fillcolor="black"', '<w10:wrap xmlns:w10="urn:schemas-microsoft-com:office:word" type="square"/>')
    };
    for (const [name, drawing] of Object.entries(cases)) assert.equal(await covers(p(drawing + NAME)), 0, name);
    // A stamp in the free space beside a centered heading keeps only its own note
    const { parsed } = await convertBody(p(box(solid('FFFFFF'), { x: 370, width: 90, height: 30, text: r('TEDBİR') }) + r('ASLİYE HUKUK MAHKEMESİNE'), '<w:jc w:val="center"/>'));
    assert.deepEqual(plain(parsed.findings).map(({ code }) => code), ['textBoxes']);
    assert.equal(await covers(p(`<w:r><w:rPr><w:vanish/></w:rPr>${box(solid('000000')).slice('<w:r>'.length)}` + NAME)), 0, 'hidden');
});

test('a picture in front of a line covers it unless it is seen through', async () => {
    const media = data => ({ media: { 'image1.png': data } });
    const body = p(picture() + NAME);
    const signature = (x, y) => (Math.abs(y - 5) < 1 ? 255 : 0);
    for (const filter of [0, 1]) {
        assert.equal(await covers(body, media(png(() => 255, filter))), 1, 'opaque, though it has alpha');
        assert.equal(await covers(body, media(png(signature, filter))), 0, 'a signature on a clear ground');
    }
    assert.equal(await covers(p(picture({}, '<a:alphaModFix amt="50000"/>') + NAME), media(png(() => 255))), 0, 'faded');
    assert.equal(await covers(p(picture({ x: 330, width: 80 }) + NAME), media(png(() => 255))), 0, 'beside the text');
});

test('a tick box below a text box the text wraps around covers nothing, as Word sets its paragraph under that box', async () => {
    const tick = options => box(solid('FFFFFF'), { x: 2, y: 3, width: 10, height: 10, text: '', depth: 9, ...options });
    const list = options => ['Vekâletname', 'Nüfus kayıt örneği', 'Tapu kaydı'].map(name => p(tick(options) + r(name), '<w:ind w:left="720"/>')).join('');
    const wraps = { 'top and bottom': '<wp:wrapTopAndBottom/>', square: '<wp:wrapSquare wrapText="bothSides"/>' };
    const form = options => box(solid('FFFFFF'), { width: 440, height: 70, text: r('Başvuranın adı ve adresi'), depth: 1, ...options });
    for (const [name, wrap] of Object.entries(wraps)) {
        assert.equal(await covers(p(form({ wrap })) + list()), 0, name);
        assert.equal(await covers(p(form({ wrap }) + tick({ width: 14 }))), 1, `${name}: in the box's own paragraph`);
        assert.equal(await covers(p(form({ wrap, depth: 20 }) + tick({ width: 14 }) + r('Ek'), '<w:ind w:left="720"/>')), 0, `${name}: under the box`);
        assert.equal(await covers(p(form({ wrap })) + p(tick({ y: -30, width: 14 }) + r('Tapu kaydı'))), 1, `${name}: pulled up over it`);
        assert.equal(await covers(p(form({ wrap })) + p(box(solid('000000'), { width: 100 }) + r('Tapu kaydı'))), 1, `${name}: on the words under it`);
    }
    const pair = form({ wrap: wraps.square, width: 200 }) + form({ wrap: wraps.square, width: 200, x: 230 });
    assert.equal(await covers(p(pair) + list()), 0, 'two side by side');
    // Beside a narrow box the lines go on at its side, and without a wrap under it
    assert.equal(await covers(p(form({ wrap: wraps.square, width: 100 })) + p(tick({ y: 10, width: 14 }) + r('Tapu kaydı'), '<w:ind w:left="2400"/>')), 1, 'narrow');
    assert.equal(await covers(p(form({ y: 20 })) + p(tick({ width: 14, y: 20 }) + r('Tapu kaydı'), '<w:ind w:left="720"/>')), 2, 'no wrap');
    const old = type => vml('height:70pt;width:440pt;z-index:1', '', `<w10:wrap xmlns:w10="urn:schemas-microsoft-com:office:word" type="${type}"/><v:textbox><w:txbxContent>${p(r('Başvuranın adı'))}</w:txbxContent></v:textbox>`);
    assert.equal(await covers(p(old('topAndBottom')) + list()), 0, 'VML');
    assert.equal(await covers(p(old('square')) + list()), 0, 'VML, square');
});

const INLINE_PICTURE = `<w:r><w:drawing><wp:inline><wp:extent cx="${300 * EMU}" cy="${200 * EMU}"/><wp:docPr id="3" name="Ekran"/>` +
    `${/<a:graphic>.*<\/a:graphic>/.exec(picture())[0]}</wp:inline></w:drawing></w:r>`;
const opaque = { media: { 'image1.png': png(() => 255) } };

test('a shape over a part of a picture is reported, as the whole picture shows in the UDF', async () => {
    const bar = options => box(solid('000000'), { x: 50, y: 60, width: 80, height: 14, ...options });
    const cases = {
        'in its paragraph': p(bar() + INLINE_PICTURE),
        'in the paragraph after it': p(INLINE_PICTURE) + p(bar({ y: -100 }) + r('Ek-1')),
        'in a cell': table([[p(r('Ek'))], [p(bar() + INLINE_PICTURE)]]),
        'larger than the picture': p(bar({ x: -10, y: -10, width: 330, height: 220 }) + INLINE_PICTURE),
        'the text wraps around the picture': p(picture({ width: 200, height: 150, wrap: '<wp:wrapSquare wrapText="bothSides"/>', depth: 1 }) + bar({ depth: 9 }))
    };
    for (const [name, body] of Object.entries(cases)) assert.equal(await covers(body, opaque), 1, name);
});

test('an outline, an arrow or a caption by a picture, and a picture on another or behind a text box, cover no picture', async () => {
    const caption = options => box(solid('FFFFFF'), { text: r('Ek-1'), ...options });
    const cases = {
        'red frame': p(box('<a:noFill/>', { x: 50, y: 50, width: 80, height: 40, line: `<a:ln w="28575">${solid('FF0000')}</a:ln>` }) + INLINE_PICTURE),
        'red arrow': p(box(solid('FF0000'), { prst: 'rightArrow', x: 50, y: 50, width: 80, height: 40 }) + INLINE_PICTURE),
        'caption beside it': p(caption({ x: 305, y: 50, width: 100, height: 40 }) + INLINE_PICTURE),
        'caption under it': p(caption({ y: 204, width: 300 }) + INLINE_PICTURE),
        'picture on a picture': p(picture({ width: 150, height: 100, depth: 1 }) + picture({ x: 100, y: 20, width: 150, height: 100, depth: 2 })),
        'page background': p(picture({ from: ['page', 'page'], width: 595, height: 842, behind: 1, depth: 1 }) +
            caption({ from: ['page', 'page'], x: 200, y: 500, depth: 9 }))
    };
    for (const [name, body] of Object.entries(cases)) assert.equal(await covers(body, opaque), 0, name);
});

test('a member of an inline group covers the text box or picture below it in the group', async () => {
    const GROUP = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
    const place = (x, width, more = '') => `<a:xfrm><a:off x="${x * EMU}" y="0"/><a:ext cx="${width * EMU}" cy="${40 * EMU}"/>${more}</a:xfrm>`;
    const group = members => `<w:r><w:drawing><wp:inline><wp:extent cx="${300 * EMU}" cy="${40 * EMU}"/><wp:docPr id="4" name="Grup"/><a:graphic>` +
        `<a:graphicData uri="${GROUP}"><wpg:wgp xmlns:wpg="${GROUP}"><wpg:grpSpPr>${place(0, 300, `<a:chOff x="0" y="0"/><a:chExt cx="${300 * EMU}" cy="${40 * EMU}"/>`)}</wpg:grpSpPr>` +
        `${members}</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
    const name = wsp('<a:noFill/>', { text: NAME, xfrm: place(0, 140) });
    const photo = /<pic:pic>.*<\/pic:pic>/.exec(picture())[0].replace('<pic:spPr/>', `<pic:spPr>${place(0, 140)}</pic:spPr>`);
    const bar = x => wsp(solid('000000'), { xfrm: place(x, 100) });
    assert.equal(await covers(p(group(name + bar(0)))), 1, 'text box');
    assert.equal(await covers(p(group(photo + bar(0))), opaque), 1, 'picture');
    assert.equal(await covers(p(group(name + bar(150)))), 0, 'beside it');
    assert.equal(await covers(p(group(bar(0) + name))), 0, 'below it');

    const old = left => '<w:r><w:pict><v:group style="width:400pt;height:20pt" coordorigin="0,0" coordsize="4000,200">' +
        `<v:rect style="position:absolute;left:0;top:0;width:1000;height:200"><v:textbox><w:txbxContent>${p(NAME)}</w:txbxContent></v:textbox></v:rect>` +
        `<v:rect style="position:absolute;left:${left};top:0;width:1000;height:200" fillcolor="black"/></v:group></w:pict></w:r>`;
    assert.equal(await covers(p(old(0))), 1);
    assert.equal(await covers(p(old(1500))), 0);
});

test('a long document with thousands of shapes is looked through in a moment', async () => {
    const body = p(box(solid('000000'), { x: 600, y: -400, height: 5 }) + r(LONG.repeat(3))).repeat(1500);
    const start = Date.now();
    assert.equal(await covers(body), 0);
    assert.ok(Date.now() - start < 12000);
});

const contents = (doc, content) => [...doc.querySelectorAll('content')].map(el => [content.substr(Number(el.getAttribute('startOffset')), Number(el.getAttribute('length'))),
    el.getAttribute('foreground'), el.getAttribute('background')]);
const BLACK = '-16777216';
const NAVY = String((0xFF1F3864 | 0));

test('text the lost shading of its paragraph or text box hid stays hidden, and is reported', async () => {
    const cell = await convertBody(table([[p(r('Gizli ad', color('1F3864')), shd('1F3864'))]]) + p(r('Son')));
    assert.deepEqual(contents(cell.doc, cell.content).find(([text]) => text === 'Gizli ad'), ['Gizli ad', NAVY, NAVY]);
    assert.deepEqual(found(cell.parsed, 'sameColorText'), { code: 'sameColorText', count: 1, examples: [],
        occurrences: [{ example: '', location: { kind: 'cell', table: 1, row: 1, cell: 1 } }] });

    const boxed = await convertBody(p(r('Önce') + box(solid('000000'), { y: 40, text: r('Gizli ad', color('000000')) })));
    assert.deepEqual(contents(boxed.doc, boxed.content).find(([text]) => text === 'Gizli ad'), ['Gizli ad', BLACK, BLACK]);
    assert.equal(found(boxed.parsed, 'sameColorText').count, 1);
});

test('text in the color of its own highlight, shading, cell or the page is written as it is and reported', async () => {
    const black = color('000000');
    const cases = {
        highlight: p(r('Gizli ad', `${black}<w:highlight w:val="black"/>`)),
        shading: p(r('Gizli ad', black + shd('000000'))),
        'yellow on yellow': p(r('Gizli ad', `${color('FFFF00')}<w:highlight w:val="yellow"/>`)),
        paragraph: p(r('Gizli ad', black), shd('000000')),
        cell: table([[p(r('Gizli ad', black)), shd('000000')]]),
        'white on the page': p(r('Gizli ad', color('FFFFFF')))
    };
    for (const [name, body] of Object.entries(cases)) {
        const { content, parsed } = await convertBody(body + p(r('Son')));
        assert.ok(content.includes('Gizli ad'), name);
        assert.deepEqual([found(parsed, 'sameColorText').count, found(parsed, 'sameColorText').examples], [1, []], name);
    }
    const note = await convertBody(p(r('Metin') + '<w:r><w:footnoteReference w:id="1"/></w:r>'), { footnotes: { 1: p(r('Gizli ad', color('FFFFFF'))) } });
    assert.equal(found(note.parsed, 'sameColorText').count, 1);
});

test('text that can be seen isn\'t reported: automatic color, readable or merely pale text, and white space', async () => {
    const cases = {
        'automatic color, white on black': p(r('Ad', '<w:highlight w:val="black"/>')),
        'white in a dark cell': table([[p(r('Ad', color('FFFFFF'))), shd('1F3864')]]),
        'white in a dark paragraph in a cell': table([[p(r('Ad', color('FFFFFF')), shd('1F3864'))]]),
        'its own background in a cell of its color': table([[p(r('Ad', `${color('000000')}<w:highlight w:val="yellow"/>`)), shd('000000')]]),
        'pale on white': p(r('Ad', color('D9D9D9'))),
        'red on a green as bright': p(r('Ad', color('FF0000') + shd('008000'))),
        'white dots that make room': p(r('Ad') + r('.....', color('FFFFFF')) + r(' ', color('FFFFFF')))
    };
    for (const [name, body] of Object.entries(cases)) {
        const { parsed } = await convertBody(body + p(r('Son')));
        assert.equal(found(parsed, 'sameColorText'), undefined, name);
    }
});

test('words blacked out in a cell of a footnote\'s table stay unseen, and white ones in it can be read', async () => {
    const reference = p(r('Metin') + '<w:r><w:footnoteReference w:id="1"/></w:r>');
    const cellOf = (text, value, bar) => convertBody(reference, { footnotes: { 1: table([[p(r(text, color(value))), bar]]) + p(r('Not')) } });
    for (const bar of ['<w:shd w:val="solid" w:color="auto" w:fill="auto"/>', '<w:shd w:val="clear" w:color="auto" w:fill="000000"/>']) {
        const black = await cellOf('Gizli ad', '000000', bar);
        assert.deepEqual(contents(black.doc, black.content).find(([text]) => text === 'Gizli ad'), ['Gizli ad', BLACK, BLACK]);
        assert.equal(found(black.parsed, 'sameColorText')?.count, 1);
        const white = await cellOf('Okunan', 'FFFFFF', bar);
        assert.deepEqual(contents(white.doc, white.content).find(([text]) => text === 'Okunan'), ['Okunan', WHITE, BLACK]);
        assert.equal(found(white.parsed, 'sameColorText'), undefined);
    }
});

test('a solid shading in the automatic color is a black bar: black text in it stays unseen, automatic text is white', async () => {
    const solids = ['w:color="auto" w:fill="auto"', 'w:color="auto" w:fill="FFFF00"', 'w:fill="auto"', '']
        .map(rest => `<w:shd w:val="solid" ${rest}/>`);
    const places = {
        run: (rPr, bar) => p(r('Gizli ad', rPr + bar)),
        paragraph: (rPr, bar) => p(r('Gizli ad', rPr), bar),
        cell: (rPr, bar) => table([[p(r('Gizli ad', rPr)), bar]])
    };
    for (const [place, body] of Object.entries(places)) {
        for (const bar of solids) {
            const black = await convertBody(body(color('000000'), bar) + p(r('Son')));
            const [, foreground, background] = contents(black.doc, black.content).find(([text]) => text === 'Gizli ad');
            // A shaded paragraph is written as a one-cell table
            const behind = place === 'run' ? background : black.doc.querySelector('cell').getAttribute('fillColor');
            assert.deepEqual([foreground, behind], [BLACK, BLACK], `${place} ${bar}`);
            assert.equal(found(black.parsed, 'sameColorText')?.count, 1, `${place} ${bar}`);

            const automatic = await convertBody(body('', bar) + p(r('Son')));
            assert.equal(found(automatic.parsed, 'sameColorText'), undefined, `${place} ${bar}`);
            assert.equal(contents(automatic.doc, automatic.content).find(([text]) => text === 'Gizli ad')[1], '-1', `${place} ${bar}`);
        }
    }
    // The theme's color wins over black, and one that can't be read is ignored as before
    const theme = '<?xml version="1.0"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="x"><a:accent1><a:srgbClr val="FFC000"/></a:accent1></a:clrScheme></a:themeElements></a:theme>';
    const seen = await convertBody(p(r('Tema', color('000000') + '<w:shd w:val="solid" w:color="auto" w:themeColor="accent1" w:fill="auto"/>') +
        r('Bozuk', color('000000') + '<w:shd w:val="solid" w:color="12" w:fill="FF0000"/>')), { theme });
    assert.deepEqual(contents(seen.doc, seen.content).filter(([text]) => ['Tema', 'Bozuk'].includes(text)), [['Tema', BLACK, String(0xFFFFC000 | 0)], ['Bozuk', BLACK, null]]);
    assert.equal(found(seen.parsed, 'sameColorText'), undefined);
});

const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const fill = (alpha, name = 'srgbClr', val = '000000') => `<w14:textFill ${W14}><w14:solidFill><w14:${name} w14:val="${val}">` +
    `${alpha === null ? '' : `<w14:alpha w14:val="${alpha}"/>`}</w14:${name}></w14:solidFill></w14:textFill>`;
const NO_FILL = `<w14:textFill ${W14}><w14:noFill/></w14:textFill>`;
const OUTLINE = `<w14:textOutline ${W14} w14:w="9525"><w14:solidFill><w14:srgbClr w14:val="FF0000"/></w14:solidFill></w14:textOutline>`;
const WHITE = '-1';

test('text whose fill is transparent stays unseen on whatever is behind it, and is reported without its words', async () => {
    const theme = '<?xml version="1.0"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="x"><a:dk1><a:srgbClr val="000000"/></a:dk1></a:clrScheme></a:themeElements></a:theme>';
    const drawnAs = async (body, options) => {
        const { doc, content, parsed } = await convertBody(body + p(r('Son')), options);
        assert.deepEqual([found(parsed, 'sameColorText')?.count, found(parsed, 'sameColorText')?.examples, found(parsed, 'textEffects')], [1, [], undefined]);
        return contents(doc, content).find(([text]) => text.includes('Gizli ad')).slice(1);
    };
    for (const rPr of [fill(100000), fill(99000), fill(90000), fill(100000, 'schemeClr', 'tx1'), color('000000') + fill(100000), NO_FILL]) {
        assert.deepEqual(await drawnAs(p(r('Gizli ad', rPr)), { theme }), [WHITE, null], rPr);
    }
    const hidden = r('Gizli ad', fill(100000));
    assert.deepEqual(await drawnAs(table([[p(hidden), shd('1F3864')]])), [NAVY, null], 'cell');
    assert.deepEqual(await drawnAs(p(hidden, shd('1F3864'))), [NAVY, null], 'paragraph written as a box');
    // The line under its blanks is as transparent as its letters
    const { doc, content } = await convertBody(table([[p(r('Ad:') + r('     ', `<w:u w:val="single"/>${fill(100000)}`)), shd('1F3864')]]));
    assert.equal(contents(doc, content).find(([text]) => text === '     ')[1], NAVY, 'underlined blanks');
    assert.deepEqual(await drawnAs(table([[p(hidden, shd('1F3864'))]])), [NAVY, NAVY], 'paragraph in a cell');
    assert.deepEqual(await drawnAs(p(r('Gizli ad', `${fill(100000)}<w:highlight w:val="black"/>`))), [BLACK, BLACK], 'highlight');
    assert.deepEqual(await drawnAs(p(r('kutu') + box('<a:noFill/>', { text: hidden }))), [WHITE, null], 'on the page');
    assert.deepEqual(await drawnAs(p(r('kutu') + box('<a:blipFill><a:blip r:embed="yok"/></a:blipFill>', { text: hidden }))), [WHITE, WHITE], 'unknown fill');
    assert.deepEqual(await drawnAs(p(r('Metin') + '<w:r><w:footnoteReference w:id="1"/></w:r>'), { footnotes: { 1: p(hidden) } }), [WHITE, null], 'note');
});

test('text whose transparent fill still shows is kept as it is: partly transparent, outlined, or opaque again in a later layer', async () => {
    const styles = `<w:style w:type="paragraph" w:styleId="Saydam"><w:name w:val="Saydam"/><w:rPr>${fill(100000)}</w:rPr></w:style>`;
    const codes = async (rPr, pPr = '') => {
        const { doc, content, parsed } = await convertBody(p(r('Görünen ad', rPr), pPr), { styles });
        return [contents(doc, content).find(([text]) => text === 'Görünen ad')[1], plain(parsed.findings).map(({ code }) => code)];
    };
    assert.deepEqual(await codes(fill(50000)), [BLACK, ['textEffects']]);
    assert.deepEqual(await codes(fill(0)), [BLACK, []]);
    assert.deepEqual(await codes(fill(null)), [BLACK, []]);
    assert.deepEqual(await codes(fill(100000) + OUTLINE), [BLACK, ['textEffects']]);
    assert.deepEqual(await codes(fill(100000) + OUTLINE.replace('w14:val="FF0000"/>', 'w14:val="FF0000"><w14:alpha w14:val="100000"/></w14:srgbClr>')), [WHITE, ['sameColorText']]);
    assert.deepEqual(await codes(NO_FILL + OUTLINE), [null, ['textEffects']]);
    assert.deepEqual(await codes(fill(null), '<w:pStyle w:val="Saydam"/>'), [BLACK, []]);
    assert.deepEqual(await codes('', '<w:pStyle w:val="Saydam"/>'), [WHITE, ['sameColorText']]);
});

test('a list marker with a transparent fill stays unseen with its text', async () => {
    const numbering = '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="Tanık %1:"/>' +
        `<w:rPr>${fill(100000)}</w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`;
    const { doc, content, parsed } = await convertBody(p(r('Metin'), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'), { numbering });
    assert.equal(contents(doc, content).find(([text]) => text.startsWith('Tanık'))[1], WHITE);
    assert.equal(found(parsed, 'sameColorText').count, 1);
});

test('yellow too pale to be read on white is reported, a full yellow isn\'t', async () => {
    const pale = await convertBody(p(r('Soluk ad', color('FFFFC0'))) + p(r('Son')));
    assert.ok(pale.content.includes('Soluk ad'));
    assert.equal(found(pale.parsed, 'sameColorText').count, 1);
    const yellow = await convertBody(p(r('Sarı ad', color('FFFF00'))) + p(r('Son')));
    assert.equal(found(yellow.parsed, 'sameColorText'), undefined);
});

test('words of 1 point or less are written in their size and reported without being quoted', async () => {
    const size = halves => `<w:sz w:val="${halves}"/><w:szCs w:val="${halves}"/>`;
    const tiny = p(r('Metin ') + r('Gizli ad', size(2)));
    const styles = `<w:style w:type="character" w:styleId="Minik"><w:name w:val="Minik"/><w:rPr>${size(1)}</w:rPr></w:style>`;
    const note = '<w:r><w:footnoteReference w:id="1"/></w:r>';
    const cases = {
        body: [tiny],
        style: [p(r('Gizli ad', '<w:rStyle w:val="Minik"/>')), { styles }],
        cell: [table([[tiny]])],
        'text box': [p(r('Önce') + box(solid('FFFFFF'), { text: r('Gizli ad', size(2)) }))],
        header: [p(r('Metin')), { parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: tiny }],
            sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>' }],
        footnote: [p(r('Metin') + note), { footnotes: { 1: tiny } }]
    };
    for (const [name, [body, options]] of Object.entries(cases)) {
        const { doc, content, parsed } = await convertBody(body + p(r('Son')), options);
        const written = [...doc.querySelectorAll('content')].find(el =>
            content.substr(Number(el.getAttribute('startOffset')), Number(el.getAttribute('length'))).includes('Gizli ad'));
        assert.ok(Number(written.getAttribute('size')) <= 1, name);
        assert.deepEqual([found(parsed, 'tinyText')?.count, found(parsed, 'tinyText')?.examples], [1, []], name);
    }
    const quiet = {
        'readable, if small': p(r('Ad', size(3))),
        'blanks and dots that make room': p(r('  ', size(2)) + r('.....', size(2)) + r('Ad')),
        superscript: p(r('Ad') + r('2', '<w:vertAlign w:val="superscript"/>')),
        'an empty paragraph': p('', `<w:rPr>${size(2)}</w:rPr>`),
        hidden: p(r('Ad') + r('Gizli ad', `<w:vanish/>${size(2)}`))
    };
    for (const [name, body] of Object.entries(quiet)) {
        assert.equal(found((await convertBody(body + p(r('Son')))).parsed, 'tinyText'), undefined, name);
    }
});

const GROUPED = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
const area = (x, y, width, height, more = '') => `<a:xfrm><a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${width * EMU}" cy="${height * EMU}"/>${more}</a:xfrm>`;
const inGroup = members => `<w:r><w:drawing><wp:inline><wp:extent cx="${300 * EMU}" cy="${40 * EMU}"/><wp:docPr id="7" name="Grup"/><a:graphic><a:graphicData uri="${GROUPED}">` +
    `<wpg:wgp xmlns:wpg="${GROUPED}"><wpg:grpSpPr>${area(0, 0, 300, 40, `<a:chOff x="0" y="0"/><a:chExt cx="${300 * EMU}" cy="${40 * EMU}"/>`)}</wpg:grpSpPr>${members}</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const gradient = (...colors) => `<a:gradFill><a:gsLst>${colors.map((val, i) => `<a:gs pos="${i * 100000}"><a:srgbClr val="${val}"/></a:gs>`).join('')}</a:gsLst></a:gradFill>`;
const pattern = (front, back) => `<a:pattFill prst="pct90"><a:fgClr><a:srgbClr val="${front}"/></a:fgClr><a:bgClr><a:srgbClr val="${back}"/></a:bgClr></a:pattFill>`;
const band = fill => `<w:r><w:drawing><wp:inline><wp:extent cx="${400 * EMU}" cy="${60 * EMU}"/><wp:docPr id="8" name="Bant"/><a:graphic><a:graphicData uri="${WPS}">${wsp(fill)}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const secret = val => r('Gizli ad', color(val));
const WHITE_TEXT = secret('FFFFFF');

/** How the text of a box is written (foreground, background), and the codes that may tell of it */
const boxed = async (body, options) => {
    const { doc, content, parsed } = await convertBody(body, options);
    const codes = plain(parsed.findings).filter(({ code }) => ['sameColorText', 'doubtfulText'].includes(code)).map(({ code }) => code);
    if (codes.length > 0) assert.ok(!JSON.stringify(plain(parsed.findings)).includes('Gizli'), JSON.stringify(plain(parsed.findings)));
    return [...contents(doc, content).find(([text]) => text === 'Gizli ad').slice(1), ...codes];
};

test('text that can\'t be seen in a text box without a plain fill stays unseen, and is reported without its words', async () => {
    const own = (fill, text = WHITE_TEXT, options = {}) => p(r('Önce') + box(fill, { y: 40, text, ...options })) + p(r('Son'));
    const unfilled = '<a:noFill/>';
    const onPage = [WHITE, null, 'sameColorText'];
    const cases = {
        'no fill': [own(unfilled), onPage],
        'a transparent fill': [own(solid('1F3864', '<a:alpha val="0"/>')), onPage],
        'in a cell': [table([[own(unfilled)]]), onPage],
        'in a dark cell, in its color': [table([[own(unfilled, secret('1F3864')), shd('1F3864')]]), [NAVY, null, 'sameColorText']],
        'far from a dark shape': [own(unfilled) + p(box(solid('000000'), { from: ['page', 'page'], x: 60, y: 600, behind: 1 })), onPage],
        'under a dark shape': [p(r('Önce') + box(unfilled, { y: 40, text: WHITE_TEXT }) + box(solid('000000'), { y: 40, depth: 9 })), onPage],
        'light gradient': [own(gradient('FFFFFF', 'FAFAFA')), onPage],
        'dark gradient': [own(gradient('000000', '0A0A0A'), secret('101010')), [String(0xFF101010 | 0), String(0xFF0A0A0A | 0), 'sameColorText']],
        pattern: [own(pattern('000000', '000000'), secret('000000')), [BLACK, BLACK, 'sameColorText']],
        'on a shape in its group': [p(inGroup(wsp(solid('000000'), { xfrm: area(0, 0, 300, 40) }) + wsp(unfilled, { xfrm: area(10, 0, 200, 40), text: secret('000000') }))), [BLACK, BLACK, 'sameColorText']],
        'on a white shape in its group': [p(inGroup(wsp(solid('FFFFFF'), { xfrm: area(0, 0, 300, 40) }) + wsp(unfilled, { xfrm: area(10, 0, 200, 40), text: WHITE_TEXT }))), onPage],
        VML: [p(r('Önce') + vml('', 'filled="f"', `<v:textbox><w:txbxContent>${p(WHITE_TEXT)}</w:txbxContent></v:textbox>`)), onPage],
        'VML in the line': [p(`<w:r><w:pict><v:shape style="width:300pt;height:40pt" filled="f"><v:textbox><w:txbxContent>${p(WHITE_TEXT)}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`), onPage]
    };
    for (const [name, [body, expected]] of Object.entries(cases)) assert.deepEqual(await boxed(body), expected, name);
    const cell = await convertBody(own(unfilled, `${r('Kutu')}</w:p>${table([[p(r('Gizli ad', color('000000'))), shd('000000')]])}<w:p>`));
    assert.equal(found(cell.parsed, 'sameColorText').count, 1, 'a black cell in a box');
    const note = '<w:r><w:footnoteReference w:id="1"/></w:r>';
    assert.deepEqual(await boxed(p(r('Metin') + note), { footnotes: { 1: own(unfilled) } }), onPage, 'note');
    assert.deepEqual(await boxed(p(r('Metin') + note), { footnotes: { 1: own('<a:blipFill><a:blip r:embed="yok"/></a:blipFill>', secret('000000')) } }), [BLACK, null, 'doubtfulText'], 'note, on a picture');
    const header = { parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: own(unfilled) }],
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708"/>' };
    assert.deepEqual(await boxed(p(r('Metin')), header), onPage, 'header');
    // The words that can be seen are quoted
    const { parsed } = await convertBody(own('<a:noFill/>', `${WHITE_TEXT}${r('Görünen söz')}`));
    assert.deepEqual(found(parsed, 'textBoxes').examples, ['Görünen söz']);
});

test('light text in a text box on something that can\'t be told stays readable, with a note that it may have been unseen', async () => {
    const title = options => box('<a:noFill/>', { text: WHITE_TEXT, depth: 9, ...options });
    const readable = [null, null, 'doubtfulText'];
    const cases = {
        'on a dark shape': p(box(solid('1F3864'), { height: 60, width: 400, depth: 1 }) + title({ y: 10, x: 20 })),
        'on a picture': p(picture({ height: 90, width: 400, depth: 1 }) + title({ y: 10, x: 20 })),
        'on a shape behind the text of the paragraph before it': p(r('Önce') + box(solid('1F3864'), { behind: 1, height: 90, width: 400 })) + p(title()),
        'on a picture in the text': p(INLINE_PICTURE) + p(title({ y: -120 }) + r('Ek-1')),
        'on a dark cell of a table before it': table([[p(r('Hücre')), shd('1F3864')]]) + p(title({ y: -14 }) + r('Metin')),
        'on a shape in the line of its paragraph': p(band(solid('1F3864')) + title({ y: 10, x: 20 })),
        'pulled up over a shape in the line before it': p(band(solid('1F3864'))) + p(title({ y: -40, x: 20 }) + r('Metin')),
        'on a line as thick as a band': p(box('', { prst: 'line', height: 0, y: 15, width: 400, depth: 1, line: `<a:ln w="${30 * EMU}">${solid('1F3864')}</a:ln>` }) + title({ y: 5, x: 10 })),
        'in a group in the line, over a dark shape': p(box(solid('1F3864'), { behind: 1, height: 60, width: 400 }) + inGroup(wsp('<a:noFill/>', { xfrm: area(10, 0, 200, 40), text: WHITE_TEXT }))),
        'on black highlighted words': p(title({ width: 100 }) + r('Uzun bir cümlenin sözleri', '<w:highlight w:val="black"/>')),
        'on an empty dark paragraph': p('', shd('1F3864')) + p(title({ y: -12 }) + r('Metin')),
        'on a dark table that floats': table([[p(r('Hücre')), shd('1F3864')]]).replace('<w:tbl>', '<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="page" w:horzAnchor="page" w:tblpX="1000" w:tblpY="8000"/></w:tblPr>') +
            p(r('Metin') + title({ from: ['page', 'page'], x: 60, y: 402 })),
        'on a dark text frame': p(r('Çerçeve'), `<w:framePr w:w="6000" w:h="600" w:vAnchor="page" w:hAnchor="page" w:x="1000" w:y="8000"/>${shd('1F3864')}`) +
            p(r('Metin') + title({ from: ['page', 'page'], x: 60, y: 402 })),
        'on a dark shape in the text box around it': p(box(solid('FFFFFF'), { width: 400, height: 90, text: r('Dış') + box(solid('1F3864'), { width: 300, depth: 1 }) + title({ y: 4 }) })),
        'by the page, near the end of the page of a dark shape': p(r(LONG.repeat(3))).repeat(12) + p(r('Metin') + box(solid('1F3864'), { from: ['page', 'page'], x: 60, y: 400, width: 450, height: 60, behind: 1 })) +
            p(r(LONG.repeat(3))) + p(r('Metin') + title({ from: ['page', 'page'], x: 80, y: 420 })),
        'half on a shape in its group': p(inGroup(wsp(solid('000000'), { xfrm: area(0, 0, 100, 40) }) + wsp('<a:noFill/>', { xfrm: area(10, 0, 200, 40), text: WHITE_TEXT }))),
        'a gradient from white to dark': p(box(gradient('FFFFFF', '000000'), { text: WHITE_TEXT })),
        'a picture as its fill': p(box('<a:blipFill><a:blip r:embed="rId_image1"/></a:blipFill>', { text: WHITE_TEXT }))
    };
    for (const [name, body] of Object.entries(cases)) assert.deepEqual(await boxed(body, opaque), readable, name);
    // A banner of the even pages' header, which isn't written
    const headers = { sectPr: '<w:headerReference w:type="even" r:id="rIdHeader1"/><w:headerReference w:type="default" r:id="rIdHeader2"/>', settings: '<w:evenAndOddHeaders/>', parts: [
        { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p(box(solid('1F3864'), { from: ['page', 'page'], width: 595, height: 90, behind: 1 })) },
        { name: 'header2.xml', root: 'hdr', type: 'header', id: 'rIdHeader2', inner: p(r('Üst bilgi')) }] };
    assert.deepEqual(await boxed(p(r('Metin') + title({ from: ['page', 'page'], x: 80, y: 30 })), headers), readable, 'on another header');
    assert.deepEqual(await boxed(p(box('<a:blipFill><a:blip r:embed="rId_image1"/></a:blipFill>', { text: secret('000000') })), opaque), [BLACK, null, 'doubtfulText'], 'black on a picture');
    // What can be seen on every color of the fill gets the nearest of them behind it
    assert.deepEqual(await boxed(p(box(gradient('1F3864', '000000'), { text: WHITE_TEXT }))), [WHITE, NAVY], 'dark gradient');
    assert.deepEqual(await boxed(p(box(gradient('FFFFFF', 'D9E2F3'), { text: secret('000000') }))), [BLACK, null], 'light gradient');
    assert.deepEqual(await boxed(p(inGroup(wsp(solid('1F3864'), { xfrm: area(0, 0, 300, 40) }) + wsp('<a:noFill/>', { xfrm: area(10, 0, 200, 40), text: WHITE_TEXT })))), [WHITE, NAVY], 'on a dark shape in its group');
});

test('VML WordArt that can\'t be seen stays unseen, and any other keeps its color or stays readable', async () => {
    const wordArt = (attributes, inner = '') => p(r('Önce') + `<w:r><w:pict><v:shapetype id="_x0000_t136"><v:textpath on="t" fitshape="t"/></v:shapetype><v:shape type="#_x0000_t136" ` +
        `style="width:300pt;height:40pt" ${attributes}>${inner}<v:textpath style="font-family:Arial;font-size:20pt" string="Gizli ad"/></v:shape></w:pict></w:r>`);
    const cases = {
        'white without an outline': [wordArt('fillcolor="white" stroked="f"'), [WHITE, null, 'sameColorText']],
        'white with a white outline': [wordArt('fillcolor="white" strokecolor="white"'), [WHITE, null, 'sameColorText']],
        transparent: [wordArt('fillcolor="black" stroked="f"', '<v:fill opacity="0"/>'), [WHITE, null, 'sameColorText']],
        'neither filled nor outlined': [wordArt('filled="f"', '<v:stroke on="f"/>'), [WHITE, null, 'sameColorText']],
        'black': [wordArt('fillcolor="black"'), [BLACK, null]],
        'dark blue': [wordArt('fillcolor="#1f3864 [3204]" stroked="f"'), [NAVY, null]],
        'white with its usual black outline': [wordArt(''), [null, null]],
        'outlined only': [wordArt('filled="f"'), [null, null]],
        'white with a shadow': [wordArt('fillcolor="white" stroked="f"', '<v:shadow on="t" color="#868686"/>'), [null, null]],
        'white in 3-D': [wordArt('fillcolor="white" stroked="f"', '<o:extrusion xmlns:o="urn:schemas-microsoft-com:office:office" on="t"/>'), [null, null]],
        gradient: [wordArt('fillcolor="white" stroked="f"', '<v:fill type="gradient" color2="black"/>'), [null, null]],
        'white on a dark shape': [p(box(solid('1F3864'), { height: 90, width: 400, behind: 1 })) + wordArt('fillcolor="white" stroked="f"'), [null, null, 'doubtfulText']]
    };
    for (const [name, [body, expected]] of Object.entries(cases)) assert.deepEqual(await boxed(body), expected, name);
});

test('white letters with an outline that shows, such as Word\'s own WordArt, are written in its color', async () => {
    const outlined = line => r('Gizli ad', `${color('FFFFFF')}<w14:textOutline xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:w="9525">${line}</w14:textOutline>`);
    const line = val => `<w14:solidFill><w14:srgbClr w14:val="${val}"/></w14:solidFill>`;
    const inBox = text => p(r('Önce') + box('<a:noFill/>', { y: 40, text }));
    assert.deepEqual(await boxed(inBox(outlined(line('1F3864')))), [NAVY, null], 'in a text box');
    assert.deepEqual(await boxed(p(outlined(line('1F3864')))), [NAVY, null], 'in the text');
    assert.deepEqual(await boxed(inBox(outlined(line('FFFFFF')))), [WHITE, null, 'sameColorText'], 'a white outline');
    assert.deepEqual(await boxed(inBox(outlined('<w14:noFill/>'))), [WHITE, null, 'sameColorText'], 'no outline');
    assert.deepEqual(await boxed(p(box(solid('1F3864'), { text: outlined(line('1F3864')) }))), [WHITE, NAVY], 'on a dark fill');
});
