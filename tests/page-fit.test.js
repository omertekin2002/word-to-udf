// The UDF has one page, so what Word lays out on a wider one (an annex on landscape paper, a document on A3)
// is brought to the written page's width: indents and tab stops are scaled, and a picture that the text area
// or its table column can't hold is made smaller, so nothing stands past the edge of the paper.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, findingSummaries } = require('./helpers');

const p = (inner, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inner}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const TAB = '<w:r><w:tab/></w:r>';
const stop = (value, twips, leader = '') => `<w:tab w:val="${value}" w:pos="${twips}"${leader ? ` w:leader="${leader}"` : ''}/>`;
const tabs = (...stops) => `<w:tabs>${stops.join('')}</w:tabs>`;
const page = (width, height, side = 1440) => `<w:pgSz w:w="${width}" w:h="${height}"/>` +
    `<w:pgMar w:top="1440" w:right="${side}" w:bottom="1440" w:left="${side}" w:header="708" w:footer="708" w:gutter="0"/>`;
// The text is 451.3 pt wide on the first, 697.9 on the second
const PORTRAIT = page(11906, 16838);
const LANDSCAPE = page(16838, 11906);
const WRITTEN = 451.3;
/** A petition on portrait paper, long enough to give the page, and an annex on another */
const PETITION = Array.from({ length: 12 }, (_, i) => p(r(`Davaya ilişkin ${i + 1}. açıklama burada yer almaktadır. `.repeat(4)))).join('');
const withAnnex = (annex, options = {}, sectPr = LANDSCAPE) =>
    convertBody(PETITION + p(r('Dilekçenin sonu'), `<w:sectPr>${PORTRAIT}</w:sectPr>`) + annex, { sectPr, ...options });

const PNG = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x01]);
const MEDIA = { media: { 'image1.png': PNG } };
const graphic = '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<pic:pic><pic:blipFill><a:blip r:embed="rId_image1"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>';
const extent = (width, height) => `<wp:extent cx="${width * 12700}" cy="${height * 12700}"/>`;
const inline = (width, height) => `<w:r><w:drawing><wp:inline>${extent(width, height)}${graphic}</wp:inline></w:drawing></w:r>`;
const front = (width, height) => '<w:r><w:drawing><wp:anchor simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
    `<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>${extent(width, height)}<wp:wrapNone/>${graphic}</wp:anchor></w:drawing></w:r>`;
const vml = (width, height) => `<w:r><w:pict><v:shape style="width:${width}pt;height:${height}pt"><v:imagedata r:id="rId_image1"/></v:shape></w:pict></w:r>`;

/** The layout of the paragraph that holds a text: its LeftIndent, RightIndent, FirstLineIndent and stops' positions */
function layoutOf({ doc, content }, text) {
    const paragraph = [...doc.querySelectorAll('elements paragraph')].find(element => {
        const pieces = [...element.querySelectorAll('[startOffset]')];
        const first = Number(pieces[0].getAttribute('startOffset'));
        const last = pieces[pieces.length - 1];
        return content.slice(first, Number(last.getAttribute('startOffset')) + Number(last.getAttribute('length'))).includes(text);
    });
    const read = name => Number(paragraph.getAttribute(name) || 0);
    return {
        left: read('LeftIndent'), right: read('RightIndent'), first: read('FirstLineIndent'),
        stops: (paragraph.getAttribute('TabSet') || '').split(',').filter(Boolean).map(item => Number(item.split(':')[0])), paragraph
    };
}
const sizes = ({ doc }) => [...doc.querySelectorAll('elements image, header image')].map(image => [Number(image.getAttribute('width')), Number(image.getAttribute('height'))]);
const shrunk = parsed => findingSummaries(parsed.findings).filter(({ code }) => code === 'shrunkImages');
const near = (actual, expected, message) => assert.ok(Math.abs(actual - expected) <= 0.15, `${message || ''} ${actual} is not ${expected}`);

test('indents and tab stops of a landscape annex are scaled to the portrait page together', async () => {
    const result = await withAnnex(
        p(r('Ek-1') + TAB + r('Dosya No: 2031/77'), tabs(stop('center', 6979), stop('right', 13958))) +
        p(r('Heyet başkanı'), '<w:ind w:left="10206"/>') +
        p(r('Açıklama satırı'), '<w:ind w:left="2000" w:right="1000" w:firstLine="708"/>') +
        p(r('a)') + TAB + r('Asılı madde'), '<w:ind w:left="720" w:hanging="360"/>'));
    const factor = WRITTEN / 697.9;
    const heading = layoutOf(result, 'Ek-1');
    near(heading.stops[0], WRITTEN / 2, 'center');
    assert.ok(heading.stops[1] <= WRITTEN && heading.stops[1] > WRITTEN - 1.5, `right stop ${heading.stops[1]}`);
    assert.equal(heading.stops.length, 2);
    near(layoutOf(result, 'Heyet').left, 510.3 * factor);
    const text = layoutOf(result, 'Açıklama satırı');
    near(text.left, 100 * factor);
    near(text.right, 50 * factor);
    near(text.left + text.first, 135.4 * factor);
    // A hanging indent and the stop Word implies there stay together
    const hanging = layoutOf(result, 'Asılı');
    near(hanging.left, 36 * factor);
    assert.equal(hanging.stops[0], hanging.left);
    // The petition's own section isn't touched
    assert.equal(layoutOf(result, 'Dilekçenin sonu').left, 0);
});

test('an annex whose layout fits the page, a narrower one and one in columns keep theirs', async () => {
    const annex = p(r('KONU') + TAB + r(': Ek beyan'), tabs(stop('left', 2160))) + p(r('Madde'), '<w:ind w:left="720"/>');
    const fits = await withAnnex(annex);
    assert.equal(layoutOf(fits, 'KONU').stops[0], 108);
    assert.equal(layoutOf(fits, 'Madde').left, 36);
    const signature = p(r('İmza sahibi'), '<w:ind w:left="5000"/>');
    assert.equal(layoutOf(await withAnnex(signature, {}, page(11906, 16838, 2000)), 'İmza').left, 250);
    assert.equal(layoutOf(await withAnnex(signature, {}, LANDSCAPE + '<w:cols w:num="2" w:space="708"/>'), 'İmza').left, 250);
    near(layoutOf(await withAnnex(signature), 'İmza').left, 250 * WRITTEN / 697.9);
});

test('a list whose markers are written as text keeps marker and text aligned when its section is scaled', async () => {
    const numbering = '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="5"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>' +
        '<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="4000" w:hanging="720"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const result = await withAnnex(p(r('Beşinci madde'), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'), { numbering });
    const factor = WRITTEN / 697.9;
    const item = layoutOf(result, 'Beşinci');
    near(item.left, 200 * factor);
    near(item.left + item.first, 164 * factor);
    assert.equal(item.stops[0], item.left);
});

test('a document on larger paper has its text and its header scaled to A4', async () => {
    const A3 = page(16838, 23811);
    const header = { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1',
        inner: p(r('Antet') + TAB + r('Sayfa üstü'), tabs(stop('right', 13958))) };
    const result = await convertBody(p(r('Heyet'), '<w:ind w:left="10206"/>'),
        { sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>' + A3, parts: [header] });
    const [right] = [...result.doc.querySelectorAll('header paragraph')].map(element => Number(element.getAttribute('TabSet').split(':')[0]));
    assert.ok(right > WRITTEN - 1.5 && right <= WRITTEN, `header stop ${right}`);
    near(layoutOf(result, 'Heyet').left, 510.3 * WRITTEN / 697.9);
});

test('indents never leave a body line less than a word\'s room, but a cell\'s narrow lines stay', async () => {
    const result = await convertBody(p(r('Vekil adı'), '<w:ind w:left="8800"/>') + p(r('Çok sağda'), '<w:ind w:firstLine="8800"/>') +
        p(r('Orta sütun'), '<w:ind w:left="4600" w:right="4000"/>'), { sectPr: PORTRAIT });
    const room = ({ left, right, first }) => WRITTEN - right - Math.max(left, left + first);
    for (const text of ['Vekil', 'Çok sağda', 'Orta']) assert.ok(room(layoutOf(result, text)) >= 60, text);
    assert.equal(layoutOf(result, 'Orta').right, 200);
    // One Word starts past the edge of the paper, where nobody sees it, isn't brought into view
    const hidden = await convertBody(p(r('Kâğıdın dışında'), '<w:ind w:left="20000"/>') + p(r('Görünen')), { sectPr: PORTRAIT });
    assert.equal(layoutOf(hidden, 'dışında').left, 1000);
    const cell = '<w:tbl><w:tblGrid><w:gridCol w:w="1200"/><w:gridCol w:w="7000"/></w:tblGrid><w:tr>' +
        `<w:tc><w:tcPr><w:tcW w:w="1200" w:type="dxa"/></w:tcPr>${p(r('Dar'), '<w:ind w:left="400"/>')}</w:tc><w:tc><w:tcPr><w:tcW w:w="7000" w:type="dxa"/></w:tcPr>${p(r('Geniş'))}</w:tc></w:tr></w:tbl>`;
    assert.equal(layoutOf(await convertBody(cell + p(r('Son')), { sectPr: PORTRAIT }), 'Dar').left, 20);
});

for (const [name, picture] of [['inline', inline], ['in front of the text', front], ['VML', vml]]) {
    test(`a picture ${name} larger than the text area is made smaller, in proportion, and noted`, async () => {
        const wide = await withAnnex(p(picture(694, 372)) + p(r('Kroki')), MEDIA);
        assert.deepEqual(sizes(wide), [[451, 241]]);
        assert.deepEqual(shrunk(wide.parsed), [{ code: 'shrunkImages', count: 1, examples: [] }]);
        // A scanned page: its height decides too
        const scan = await convertBody(p(picture(595, 842) + r('Vekâletname')), { sectPr: PORTRAIT, ...MEDIA });
        const [[width, height]] = sizes(scan);
        assert.ok(width <= WRITTEN && height <= 698, `${width}x${height}`);
        assert.ok(Math.abs(width / height - 595 / 842) < 0.003, `${width}x${height}`);
        assert.deepEqual(shrunk(scan.parsed), [{ code: 'shrunkImages', count: 1, examples: ['Vekâletname'] }]);
    });
}

test('a picture that fits keeps its size, within a rounding error too, and one barely too wide isn\'t noted', async () => {
    const result = await convertBody(p(inline(300, 200)) + p(inline(452, 100)) + p(inline(460, 100)), { sectPr: PORTRAIT, ...MEDIA });
    assert.deepEqual(sizes(result), [[300, 200], [452, 100], [451, 98]]);
    assert.deepEqual(shrunk(result.parsed), []);
});

test('a picture\'s paragraph gives up its indents before the picture gets small', async () => {
    const result = await convertBody(p(inline(400, 100), '<w:ind w:left="2000"/>') + p(inline(120, 120) + r('Kaşe'), '<w:ind w:left="7600"/>') +
        p(inline(440, 100) + r('Şema'), '<w:ind w:left="400"/>'), { sectPr: PORTRAIT, ...MEDIA });
    const [alone, stamp, scheme] = sizes(result);
    assert.deepEqual(alone, [400, 100]);
    assert.ok(stamp[0] >= 89 && stamp[0] <= 90, `stamp ${stamp}`);
    near(layoutOf(result, 'Kaşe').left, WRITTEN - 90);
    // Little is missing, so the text keeps its place
    assert.deepEqual(scheme, [431, 98]);
    assert.equal(layoutOf(result, 'Şema').left, 20);
});

test('in a table made narrower, the pictures and indents of its cells are fitted to the columns', async () => {
    const cell = (twips, inner) => `<w:tc><w:tcPr><w:tcW w:w="${twips}" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
    const table = '<w:tbl><w:tblPr><w:tblW w:w="13900" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="6950"/><w:gridCol w:w="6950"/></w:tblGrid>' +
        `<w:tr>${cell(6950, p(inline(330, 100) + r('Fotoğraf')))}${cell(6950, p(r('Sağda duran'), '<w:ind w:left="5000"/>'))}</w:tr></w:tbl>`;
    const result = await withAnnex(table + p(r('Son')), MEDIA);
    const [column] = result.doc.querySelector('table').getAttribute('columnSpans').split(',').map(Number);
    const [[width, height]] = sizes(result);
    assert.ok(width <= column && width > column - 14, `${width} in ${column}`);
    assert.ok(Math.abs(width / height - 3.3) < 0.05);
    assert.deepEqual(shrunk(result.parsed), [{ code: 'shrunkImages', count: 1, examples: ['Fotoğraf'] }]);
    const { left } = layoutOf(result, 'Sağda');
    assert.ok(left < 170 && column - 10.8 - left >= 59.9, `left ${left} in ${column}`);
});

test('text Word starts past the edge of a wider page\'s paper isn\'t scaled into view', async () => {
    const result = await withAnnex(p(r('Kâğıdın dışında'), '<w:ind w:left="15600"/>') + p(r('İmza sahibi'), '<w:ind w:left="8000"/>'));
    assert.equal(layoutOf(result, 'dışında').left, 780);
    near(layoutOf(result, 'İmza').left, 400 * WRITTEN / 697.9);
});

test('one short line that fits far to the right keeps its place', async () => {
    const result = await convertBody(p(r('1/3'), '<w:ind w:left="8400"/>') + p(r('Bilirkişi kurulu başkanı'), '<w:ind w:left="8400"/>'), { sectPr: PORTRAIT });
    assert.equal(layoutOf(result, '1/3').left, 420);
    near(layoutOf(result, 'Bilirkişi').left, WRITTEN - 60);
});

test('a picture that starts the first line of a hanging paragraph has the whole line', async () => {
    const result = await convertBody(p(inline(440, 50) + '<w:r><w:br/></w:r>' + r('Kroki'), '<w:ind w:left="720" w:hanging="720"/>'), { sectPr: PORTRAIT, ...MEDIA });
    assert.deepEqual(sizes(result), [[440, 50]]);
    assert.equal(layoutOf(result, 'Kroki').left, 36);
});

test('a column too narrow for its picture is widened as Word does, unless the table\'s layout is fixed', async () => {
    const cell = (twips, inner, span = 1) => `<w:tc><w:tcPr><w:tcW w:w="${twips}" w:type="dxa"/><w:gridSpan w:val="${span}"/></w:tcPr>${inner}</w:tc>`;
    const table = (grid, rows, tblPr = '') => `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid>${grid.map(width => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>` +
        `${rows.map(cells => `<w:tr>${cells.join('')}</w:tr>`).join('')}</w:tbl>`;
    const written = async body => {
        const result = await convertBody(body + p(r('Son')), { sectPr: PORTRAIT, ...MEDIA });
        return { result, size: sizes(result)[0], columns: result.doc.querySelector('table').getAttribute('columnSpans').split(',').map(Number) };
    };
    for (const narrow of [20, 1000]) {
        const { result, size, columns } = await written(table([narrow, 8000], [[cell(narrow, p(inline(120, 60))), cell(8000, p(r('Baro')))]]));
        assert.deepEqual(size, [120, 60]);
        assert.ok(columns[0] >= 130 && columns[0] <= 132 && columns[1] >= 300, `${columns}`);
        assert.deepEqual(shrunk(result.parsed), []);
    }
    // A picture across two columns widens both
    const across = await written(table([2000, 2000, 5000], [[cell(4000, p(inline(300, 100)), 2), cell(5000, p(r('Ek')))],
        [cell(2000, p(r('Bir'))), cell(2000, p(r('İki'))), cell(5000, p(r('Üç')))]]));
    assert.deepEqual(across.size, [300, 100]);
    assert.equal(across.columns[0], across.columns[1]);
    // The other column keeps the room its longest word needs, and the picture gives way
    const word = 'Muvaffakiyetsizleştiricileştiriveremeyebileceklerimizden';
    const tight = await written(table([2000, 7000], [[cell(2000, p(inline(440, 100))), cell(7000, p(r(word)))]]));
    assert.ok(tight.columns[1] > word.length * 5 && tight.size[0] <= tight.columns[0], `${tight.columns} ${tight.size}`);
    // Word cuts the picture off at the cell's edge in a fixed layout: there it is made smaller
    const fixed = await written(table([1000, 8000], [[cell(1000, p(inline(120, 60))), cell(8000, p(r('Baro')))]], '<w:tblLayout w:type="fixed"/>'));
    assert.deepEqual(fixed.columns, [50, 400]);
    assert.ok(fixed.size[0] <= 50, `${fixed.size}`);
    assert.equal(shrunk(fixed.result.parsed).length, 1);
    // A picture that fits its column, its margins included, moves nothing
    assert.deepEqual((await written(table([3000, 6000], [[cell(3000, p(inline(150, 60))), cell(6000, p(r('Baro')))]]))).columns, [150, 300]);
});

test('on paper a little wider, only what stands past the edge is scaled, and a label column stays', async () => {
    const LETTER = page(12240, 15840);
    const result = await convertBody(p(r('DAVACI') + TAB + r(': Ad Soyad'), tabs(stop('left', 2300))) + p(r('İmza sahibi'), '<w:ind w:left="5800"/>') +
        p(r('Tarih') + TAB + r('01.02.2031'), tabs(stop('right', 9360))), { sectPr: LETTER });
    assert.equal(layoutOf(result, 'DAVACI').stops[0], 115);
    assert.equal(layoutOf(result, 'İmza').left, 290);
    const [right] = layoutOf(result, 'Tarih').stops;
    assert.ok(right > WRITTEN - 1.5 && right <= WRITTEN, `right stop ${right}`);
});
