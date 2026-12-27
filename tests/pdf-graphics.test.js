const { test } = require('node:test');
const assert = require('node:assert/strict');
const { PdfPage, buildPdf, convertPdf } = require('./helpers/pdf');

// What a PDF page shows, and what it hides: the order things are painted in, scans with text printed
// over them, drawings, check boxes and damaged pictures

const BODY = 'Davaya ilişkin belgeler ekte sunulmuş olup incelenmesi ve değerlendirilmesi saygıyla talep olunur.';
const textOf = paragraph => paragraph.runs.map(run => (run.type === 'tab' ? '→' : run.type === 'image' ? '[image]' : run.text)).join('');
const texts = elements => Array.from(elements, element => (element.type === 'paragraph' ? textOf(element) : `<${element.type}>`)).filter(text => text !== '');
const imagesOf = elements => elements.flatMap(element => (element.runs || []).filter(run => run.type === 'image'));
const convert = (pages, options) => convertPdf(buildPdf([].concat(pages)), options);

/** A page with two paragraphs, so what a test adds isn't all there is */
function letterPage() {
    const page = new PdfPage();
    page.paragraph(80, BODY);
    page.paragraph(700, BODY);
    return page;
}

/** Rows of writing, as a scanner sees them */
const written = (column, row) => (row % 4 === 1 && column > 6 && column < 50 && column % 5 !== 0 ? 20 : 250);
const scan = (page, options) => page.picture(0, 0, page.width, page.height, { columns: 120, rows: 170, gray: written, ...options });

/** A filled or stroked path through points given with y down */
function shape(page, points, paint) {
    const [first, ...rest] = points.map(([x, y]) => `${x} ${page.height - y}`);
    return page.raw(`q ${paint.color || '0 0 0 rg 0 0 0 RG'} ${paint.width || 1} w ${first} m ${rest.map(point => `${point} l`).join(' ')} ${paint.close ? 'h ' : ''}${paint.operator} Q`);
}

/** A circle, of four curves */
function circle(page, x, y, radius, paint) {
    const c = radius * 0.5523;
    const up = page.height - y;
    return page.raw(`q ${paint.color || '0 0 0 rg 0 0 0 RG'} 1 w ${x + radius} ${up} m ${x + radius} ${up + c} ${x + c} ${up + radius} ${x} ${up + radius} c ` +
        `${x - c} ${up + radius} ${x - radius} ${up + c} ${x - radius} ${up} c ${x - radius} ${up - c} ${x - c} ${up - radius} ${x} ${up - radius} c ` +
        `${x + c} ${up - radius} ${x + radius} ${up - c} ${x + radius} ${up} c ${paint.operator} Q`);
}

const box = (page, x, y, size) => shape(page, [[x, y], [x + size, y], [x + size, y + size], [x, y + size]], { close: true, operator: 'S' });

test('text blacked out later is never written, only a bar where it was, and the note doesn\'t quote it', async () => {
    const page = letterPage();
    page.text(72, 200, 'Kimlik no:').text(140, 200, '12345678901').text(220, 200, 'olan taraf');
    page.fill(138, 189, 212, 204, '0 0 0');
    const { parsed, xml, codes } = await convert(page);
    assert.ok(!xml.includes('12345678901'));
    assert.ok(!JSON.stringify(parsed.findings).includes('1234'));
    const line = texts(parsed.elements).find(text => text.startsWith('Kimlik no:'));
    assert.match(line, /^Kimlik no: ?→?█+ ?→?olan taraf$/);
    assert.ok(codes.includes('pdfCoveredText'));
});

test('a bar a little too high still hides the text; a thick line through a word doesn\'t', async () => {
    const page = letterPage();
    page.text(72, 200, 'Kimlik no:').text(140, 200, '12345678901').fill(138, 186, 212, 198.4, '0 0 0');
    page.text(72, 240, 'Üstü çizili').fill(72, 235.5, 130, 237.5, '0 0 0');
    const { xml } = await convert(page);
    assert.ok(!xml.includes('12345678901'));
    assert.ok(xml.includes('Üstü çizili'));
});

test('a bar with nothing under it is written too', async () => {
    const page = letterPage();
    page.text(72, 200, 'Tanık').fill(110, 190, 200, 203, '0 0 0').text(210, 200, 'dinlendi');
    const { parsed, codes } = await convert(page);
    assert.match(texts(parsed.elements).find(text => text.startsWith('Tanık')), /█+.*dinlendi/);
    assert.ok(!codes.includes('pdfCoveredText'));
});

test('a value painted white and typed again is written once, as the page shows it', async () => {
    const page = letterPage();
    page.text(72, 200, 'Sözleşme bedeli').text(165, 200, '10.000 TL').fill(163, 189, 222, 204, '1 1 1').text(165, 200, '25.000 TL').text(230, 200, 'olarak belirlendi');
    const { parsed, xml, codes } = await convert(page);
    assert.ok(!xml.includes('10.000'));
    assert.ok(texts(parsed.elements).some(text => /^Sözleşme bedeli.*25\.000 TL.*olarak belirlendi$/.test(text)), texts(parsed.elements).join('|'));
    assert.ok(codes.includes('pdfCoveredText'));
});

test('text under a picture painted later is left out; text painted on it stays', async () => {
    const page = letterPage();
    page.text(100, 300, 'Altta kalan isim').picture(90, 270, 260, 330, { gray: written }).text(100, 350, 'Resmin altındaki yazı');
    const { xml, codes } = await convert(page);
    assert.ok(!xml.includes('Altta kalan'));
    assert.ok(xml.includes('Resmin altındaki yazı'));
    assert.ok(codes.includes('pdfCoveredText'));
});

test('a signature over a name, as a picture or as strokes, hides no letter of it and is kept', async () => {
    const pixels = { columns: 100, rows: 40, gray: () => 10, alpha: (column, row) => (Math.abs((column % 40) - row) < 3 ? 255 : 0) };
    const picture = letterPage();
    picture.text(350, 400, 'Av. Ad Soyad').picture(340, 380, 440, 420, pixels);
    const strokes = letterPage();
    strokes.text(350, 400, 'Av. Ad Soyad');
    shape(strokes, [[340, 410], [360, 385], [375, 412], [395, 384], [410, 408], [440, 390]], { color: '0 0 0.6 RG', width: 4, operator: 'S' });
    for (const page of [picture, strokes]) {
        const { parsed, codes } = await convert(page);
        assert.ok(texts(parsed.elements).includes('Av. Ad Soyad'), texts(parsed.elements).join('|'));
        assert.equal(imagesOf(parsed.elements).length, 1);
        assert.ok(!codes.includes('pdfCoveredText'));
    }
});

test('a scan stays a picture of the page whatever is printed over it', async () => {
    const footer = 'Bu belge güvenli elektronik imza ile imzalanmıştır. Evrak doğrulama kodu ABCD-1234-EFGH, adres ornek.example';
    const page = scan(new PdfPage());
    page.text(40, 815, footer, { size: 8 });
    const { parsed, codes, drawn } = await convert(page);
    assert.deepEqual(texts(parsed.elements), ['[image]']);
    assert.ok(codes.includes('pdfScannedPages') && !codes.includes('pdfDrawings'));
    assert.equal(drawn[0].whole, true);
});

test('recognised text under a scan isn\'t used', async () => {
    const page = new PdfPage();
    for (let i = 0; i < 12; i++) page.text(72, 80 + i * 40, 'Tanınan metin hatalı olabilir ve kullanılmaz');
    const { parsed, codes } = await convert(scan(page));
    assert.deepEqual(texts(parsed.elements), ['[image]']);
    assert.ok(codes.includes('pdfScannedPages'));
});

test('typed text on a letterhead the size of the page stays text', async () => {
    const page = new PdfPage();
    page.picture(0, 0, page.width, page.height, { columns: 120, rows: 170, gray: (column, row) => (row < 12 || row > 160 ? 90 : 255) });
    for (let i = 0; i < 5; i++) page.paragraph(130 + i * 100, BODY);
    const { parsed, codes } = await convert(page);
    assert.equal(texts(parsed.elements).join(' ').split('Davaya').length, 6);
    assert.ok(codes.includes('pdfDrawings') && !codes.includes('pdfScannedPages'));
});

test('a pale picture behind lines of text is left out; a dark one is kept', async () => {
    for (const [gray, kept] of [[225, 0], [20, 1]]) {
        const page = new PdfPage();
        page.picture(150, 200, 450, 500, { gray: (column, row) => (Math.hypot(column - 30, (row - 40) * 0.75) < 25 ? gray : 255) });
        for (let i = 0; i < 6; i++) page.paragraph(100 + i * 90, BODY);
        const { parsed, codes } = await convert(page);
        assert.equal(imagesOf(parsed.elements).length, kept);
        assert.equal(codes.includes('pdfDrawings'), kept === 0);
    }
});

test('check boxes drawn as shapes become characters, ticked as they are', async () => {
    const page = letterPage();
    const label = (y, text) => page.text(100, y, text);
    box(page, 80, 191, 10);
    label(200, 'Boş');
    box(page, 80, 221, 10);
    shape(page, [[82, 223], [88, 229]], { operator: 'S' });
    shape(page, [[88, 223], [82, 229]], { operator: 'S' });
    label(230, 'Çarpı');
    box(page, 80, 251, 10);
    shape(page, [[82, 256], [84, 259], [88, 253]], { operator: 'S' });
    label(260, 'Onay');
    for (const [x0, y0, x1, y1] of [[80, 281, 90, 281], [80, 291, 90, 291], [80, 281, 80, 291], [90, 281, 90, 291]]) page.line(x0, y0, x1, y1);
    label(290, 'Dört çizgi');
    // A thick border isn't a mark
    page.fill(78, 309, 94, 325, '0 0 0').fill(81, 312, 91, 322, '1 1 1');
    label(322, 'Kalın');
    circle(page, 85, 346, 5, { operator: 'S' });
    label(350, 'Boş daire');
    circle(page, 85, 376, 5, { operator: 'S' });
    circle(page, 85, 376, 2.5, { operator: 'f' });
    label(380, 'Dolu daire');
    const { parsed, drawn } = await convert(page);
    const lines = texts(parsed.elements).map(text => text.replace('→', ' '));
    for (const line of ['☐ Boş', '☒ Çarpı', '☑ Onay', '☐ Dört çizgi', '☐ Kalın', '○ Boş daire', '◉ Dolu daire']) assert.ok(lines.includes(line), `${line} in ${lines.join('|')}`);
    assert.equal(drawn.length, 0);
});

test('squares side by side for digits aren\'t check boxes', async () => {
    const page = letterPage();
    page.table(Array.from({ length: 12 }, (_, i) => 100 + i * 14), [200, 214], [Array.from('12345678901', () => '')]);
    const { xml } = await convert(page);
    assert.ok(!xml.includes('☐'));
});

test('check boxes in a table\'s cells leave its columns alone', async () => {
    const page = letterPage();
    page.table([72, 272, 472], [200, 220], [['', '']]);
    for (const [x, text] of [[78, 'Kabul'], [278, 'Ret']]) {
        box(page, x, 205, 9);
        page.text(x + 14, 214, text);
    }
    const { parsed } = await convert(page);
    const table = parsed.elements.find(element => element.type === 'table');
    assert.equal(table.rows.length, 1);
    assert.deepEqual(Array.from(table.rows[0].cells, cell => texts(cell.elements || cell.paragraphs || cell.content).join('').replace('→', ' ')), ['☐ Kabul', '☐ Ret']);
});

test('a code made of rectangles, and a logo made of them, are written as pictures', async () => {
    const code = letterPage();
    for (let i = 0; i < 144; i++) if ((i * 7 + Math.floor(i / 12) * 5) % 3 !== 0) code.fill(100 + (i % 12) * 4, 200 + Math.floor(i / 12) * 4, 104 + (i % 12) * 4, 204 + Math.floor(i / 12) * 4, '0 0 0');
    const logo = letterPage();
    logo.fill(100, 200, 160, 230, '0.8 0 0').fill(164, 200, 194, 230, '0 0 0.7');
    for (const page of [code, logo]) {
        const { parsed, drawn } = await convert(page);
        assert.equal(imagesOf(parsed.elements).length, 1);
        assert.equal(drawn[0].rulings, true);
    }
});

test('a dotted line isn\'t taken for a picture', async () => {
    const page = letterPage();
    for (let i = 0; i < 40; i++) circle(page, 80 + i * 6, 300, 1.5, { operator: 'f' });
    const { drawn } = await convert(page);
    assert.equal(drawn.length, 0);
});

test('a chart with its labels is one picture, and the labels are reported', async () => {
    const bars = letterPage();
    [40, 70, 55, 90].forEach((height, i) => {
        bars.fill(110 + i * 40, 300 - height, 130 + i * 40, 300, '0.2 0.4 0.8');
        bars.text(113 + i * 40, 296 - height, String(height), { size: 7 }).text(110 + i * 40, 310, `202${i}`, { size: 7 });
    });
    bars.line(100, 300, 280, 300);
    const curve = letterPage();
    curve.line(100, 300, 280, 300).line(100, 200, 100, 300);
    shape(curve, [[100, 290], [150, 230], [200, 260], [270, 210]], { operator: 'S', width: 1.5 });
    [30, 20, 10].forEach((value, i) => curve.text(86, 215 + i * 30, String(value), { size: 7 }));
    for (const [page, label] of [[bars, '2021'], [curve, '20']]) {
        const { parsed, drawn, codes } = await convert(page);
        assert.equal(drawn.length, 1);
        assert.equal(drawn[0].whole, true);
        assert.ok(codes.includes('pdfFigureText'));
        assert.ok(!texts(parsed.elements).some(text => text.includes(label)));
    }
});

test('a round stamp keeps its text in the picture; a rounded frame around text is left out, with its icon kept', async () => {
    const stamp = letterPage();
    circle(stamp, 350, 400, 45, { operator: 'S' });
    stamp.text(325, 402, 'ÖRNEK', { size: 9 });
    const { parsed, drawn, codes } = await convert(stamp);
    assert.equal(drawn[0].whole, true);
    assert.ok(codes.includes('pdfFigureText') && !texts(parsed.elements).includes('ÖRNEK'));

    const frame = letterPage();
    frame.raw(`q 0 0 0 RG 1 w 310 ${842 - 380} m 490 ${842 - 380} l 500 ${842 - 380} 500 ${842 - 390} 500 ${842 - 390} c 500 ${842 - 440} l ` +
        `300 ${842 - 440} l 300 ${842 - 390} l 300 ${842 - 380} 310 ${842 - 380} 310 ${842 - 380} c h S Q`);
    circle(frame, 325, 410, 12, { color: '0.8 0 0 rg', operator: 'f' });
    frame.text(350, 405, 'e-imzalıdır').text(350, 425, 'Ad Soyad');
    const framed = await convert(frame);
    assert.ok(texts(framed.parsed.elements).some(text => text.includes('e-imzalıdır')));
    assert.equal(framed.drawn.length, 1);
    assert.ok(framed.drawn[0].box.x1 < 345);
    assert.ok(framed.codes.includes('pdfDrawings'));
});

test('a page that is one drawing, or whose text is drawn as shapes, is written as a picture', async () => {
    const plan = new PdfPage();
    for (let i = 0; i < 12; i++) shape(plan, [[60, 60 + i * 60], [530, 780 - i * 50]], { operator: 'S' });
    const result = await convert(plan);
    assert.deepEqual(texts(result.parsed.elements), ['[image]']);
    assert.ok(result.codes.includes('pdfScannedPages'));

    const outlines = new PdfPage();
    for (let row = 0; row < 10; row++) for (let word = 0; word < 6; word++) {
        const [x, y] = [72 + word * 70, 80 + row * 30];
        shape(outlines, [[x, y], [x + 25, y + 11], [x + 50, y], [x + 28, y + 4]], { close: true, operator: 'f' });
    }
    const drawnText = await convert(outlines);
    assert.deepEqual(texts(drawnText.parsed.elements), ['[image]']);
    assert.ok(drawnText.codes.includes('pdfUnreadableText'));
    assert.equal(drawnText.drawn.length, 1);
});

test('a very detailed drawing doesn\'t take a signature elsewhere along', async () => {
    const page = letterPage();
    for (let i = 0; i < 5200; i++) {
        const [x, y] = [80 + (i % 80), 200 + Math.floor(i / 80) * 0.7];
        shape(page, [[x, y], [x + 1.5, y + 1], [x + 0.5, y + 1.6]], { close: true, operator: 'f' });
    }
    shape(page, [[380, 500], [400, 470], [420, 502], [450, 480]], { operator: 'S' });
    const { drawn } = await convert(page);
    assert.equal(drawn.length, 2);
});

test('a translucent area and faint text are written as pale as they look', async () => {
    const page = letterPage();
    page.raw('/Pale gs').fill(70, 189, 300, 205, '0 0 0').raw('q /Pale gs').text(72, 260, 'Soluk yazı').raw('Q');
    const solid = new PdfPage();
    solid.raw('q /Pale gs').fill(70, 189, 300, 205, '0 0 0').raw('Q').text(72, 200, 'Gri zeminli satır');
    const { parsed } = await convert(solid);
    const run = parsed.elements.flatMap(element => element.runs || []).find(run => run.text && run.text.includes('Gri zeminli'));
    assert.ok(!run.color || run.color === '#000000', run.color);
    assert.equal((run.background || run.highlight || run.backgroundColor || '#E6E6E6').toUpperCase(), '#E6E6E6');
    const faint = await convert(page);
    const pale = faint.parsed.elements.flatMap(element => element.runs || []).find(run => run.text && run.text.includes('Soluk'));
    assert.ok(pale.color && pale.color !== '#000000' && pale.color !== '#FFFFFF');
});

test('a clip hides a line below it but not the letters it only grazes', async () => {
    const page = letterPage();
    page.raw(`q 72 ${842 - 212} 300 16 re W n`).text(72, 208, 'Görünen satır').text(72, 222, 'Gizli satır').raw('Q');
    const { parsed } = await convert(page);
    assert.ok(texts(parsed.elements).includes('Görünen satır'));
    assert.ok(!texts(parsed.elements).some(text => text.includes('Gizli')));
});

test('a picture that can\'t be decoded is reported, and a scan of one is a lost page', async () => {
    const page = letterPage();
    page.picture(100, 200, 300, 350, { isBroken: true }).picture(100, 400, 300, 500, { isMissing: true });
    const { codes, drawn, parsed } = await convert(page);
    assert.equal(drawn.length, 0);
    assert.equal(parsed.findings.find(finding => finding.code === 'pdfLostPictures').count, 2);
    assert.ok(!codes.includes('pdfLostPages'));

    for (const options of [{ isBroken: true }, { isMissing: true }]) {
        const lost = await convert([scan(new PdfPage(), options), letterPage()]);
        assert.ok(lost.codes.includes('pdfLostPages') && !lost.codes.includes('pdfScannedPages'));
        await assert.rejects(convert(scan(new PdfPage(), options)), error => error.code === 'pdfCorrupt');
    }
});

test('a picture nothing shows of adds nothing', async () => {
    const page = letterPage();
    page.picture(100, 200, 300, 350, { alpha: () => 0 });
    const clear = await convert(page);
    assert.equal(clear.drawn.length, 0);
    // Only drawing it tells that a white one is blank
    const white = await convert(letterPage().picture(100, 200, 300, 350, { gray: () => 255 }), { drawAs: () => null });
    assert.equal(imagesOf(white.parsed.elements).length, 0);
});

test('a form only Adobe Reader can show is reported first', async () => {
    const page = new PdfPage();
    page.text(72, 100, 'Please wait...');
    const xfa = '/AcroForm << /Fields [] /XFA [(template) 1 0 R] >>';
    const { parsed } = await convertPdf(buildPdf([page], { catalog: xfa }));
    assert.equal(parsed.findings[0].code, 'pdfXfaForm');
});

test('pictures side by side stay on one line, and an icon stays in its line', async () => {
    const page = letterPage();
    page.picture(80, 300, 180, 360, { gray: written }).picture(330, 300, 430, 360, { gray: (column, row) => written(column, row + 2) });
    page.picture(72, 450, 82, 460, { gray: written }).text(90, 460, 'Simgeli madde');
    const { parsed, codes } = await convert(page);
    const lines = texts(parsed.elements);
    assert.ok(lines.includes('[image]→[image]'), lines.join('|'));
    assert.ok(lines.some(text => /^\[image\]→? ?Simgeli madde$/.test(text)), lines.join('|'));
    assert.ok(!codes.includes('pdfPicturePlacement'));
});

test('a short document\'s margins leave room for its pictures', async () => {
    const page = letterPage();
    page.picture(220, 30, 370, 65, { gray: written });
    const { parsed } = await convert(page);
    assert.ok(Math.abs(parsed.pageSetup.topMargin - 30) <= 1, String(parsed.pageSetup.topMargin));

    const halves = new PdfPage();
    halves.picture(10, 10, 585, 410, { gray: written }).picture(10, 430, 585, 830, { gray: written });
    const { parsed: scans } = await convert(halves);
    const total = imagesOf(scans.elements).reduce((height, image) => height + image.height, 0);
    assert.ok(total + 12 < 841.89 - scans.pageSetup.topMargin - scans.pageSetup.bottomMargin || imagesOf(scans.elements).length === 1);
});

test('a scan measured in pixels is drawn for the size it is shown at', async () => {
    const page = new PdfPage({ size: [3000, 4200] });
    const { drawn } = await convert(scan(page, { columns: 300, rows: 420 }));
    assert.ok(drawn[0].dpi * 3000 / 72 <= 1300, `${drawn[0].dpi} dpi`);
});

test('text boxes and stamps without a look of their own are reported; markup without a remark isn\'t', async () => {
    const page = letterPage();
    page.annotate('/Subtype /FreeText /Rect [100 500 300 530] /Contents (Kutudaki metin) /DA (/Helv 10 Tf)');
    const { parsed } = await convert(page);
    assert.ok(JSON.stringify(parsed.findings).includes('Kutudaki metin'));
    const marked = letterPage();
    marked.annotate('/Subtype /Highlight /Rect [72 750 300 770] /QuadPoints [72 770 300 770 72 750 300 750] /C [1 1 0]');
    assert.ok(!(await convert(marked)).codes.includes('pdfComments'));
});

test('a logo drawn a hair larger on one page is still the header\'s', async () => {
    const pages = [0, 0.3, 0].map((more, i) => {
        const page = new PdfPage();
        shape(page, [[80, 30], [120 + more, 40], [110, 80 + more], [85, 70]], { close: true, color: '0.7 0 0 rg', operator: 'f' });
        page.paragraph(150, `${i + 1}. sayfa: ${BODY}`);
        return page;
    });
    const { parsed } = await convert(pages, { drawAs: number => (number === 2 ? 'AAAA' : 'BBBB') });
    assert.equal(imagesOf(parsed.elements).length, 0);
    assert.equal(imagesOf(parsed.header.elements || parsed.header).length, 1);
});

test('a slanted number printed across a scan doesn\'t turn the page', async () => {
    const page = scan(new PdfPage());
    page.text(150, 600, '123456789 - 123456789', { angle: 60, size: 40 });
    const { drawn } = await convert(page);
    assert.equal(drawn[0].rotation, 0);
    assert.ok(drawn[0].box.x1 < drawn[0].box.y1);
});
