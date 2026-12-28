const { test } = require('node:test');
const assert = require('node:assert/strict');
const { PdfPage, buildPdf, compositeFont, convertPdf, numberOf, numbersOf, widthOf } = require('./helpers/pdf');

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

test('a table and check boxes under an area painted later aren\'t written, nor which were ticked', async () => {
    const [xs, ys] = [[72, 230, 523], [200, 220, 240, 260]];
    const form = (page, labels = ['', '', '']) => {
        page.table(xs, ys, labels.map(label => ['', label]));
        ys.slice(0, 3).forEach((y, i) => box(page, 236, y + 5, 10));
        return shape(shape(page, [[237, 206], [245, 214]], { operator: 'S' }), [[245, 206], [237, 214]], { operator: 'S' });
    };
    const tableCount = ({ parsed }) => parsed.elements.filter(({ type }) => type === 'table').length;
    const shown = await convert(form(letterPage()));
    assert.ok(tableCount(shown) === 1 && shown.content.includes('☒') && !shown.codes.includes('pdfCoveredText'));
    for (const labels of [['', '', ''], ['      Evet', '      Hayir', '      Belirsiz']]) {
        const white = await convert(form(letterPage(), labels).fill(70, 196, 526, 264, '1 1 1'));
        assert.equal(tableCount(white), 0);
        assert.doesNotMatch(white.content, /[☐☒☑█]|Evet|Hayir/);
        assert.ok(white.codes.includes('pdfCoveredText'));
    }
    // Under a black bar it is known only that there was something
    const page = letterPage().text(100, 200, 'Evet').text(100, 220, 'Hayir');
    for (const y of [191, 211]) box(page, 80, y, 10);
    shape(shape(page, [[81, 192], [89, 200]], { operator: 'S' }), [[89, 192], [81, 200]], { operator: 'S' });
    const { parsed, content, codes, drawn } = await convert(page.fill(76, 187, 94, 225, '0 0 0'));
    assert.doesNotMatch(content, /[☐☒☑]/);
    assert.deepEqual(texts(parsed.elements).filter(text => /Evet|Hayir/.test(text)).map(text => text.replace(/[█ →]+/, '#')), ['#Evet', '#Hayir']);
    assert.ok(codes.includes('pdfCoveredText') && drawn.length === 0);
});

test('a check box painted over with white and drawn again hides nothing, unless it is another one', async () => {
    const field = isTicked => page => {
        box(page.fill(79, 189, 91, 201, '1 1 1'), 80, 190, 10);
        return isTicked ? shape(shape(page, [[82, 192], [88, 198]], { operator: 'S' }), [[88, 192], [82, 198]], { operator: 'S' }) : page;
    };
    const drawn = (...states) => convert(states.reduce((page, state) => field(state)(page), letterPage()).text(100, 200, 'Evet'));
    const again = await drawn(true, true);
    assert.ok(again.content.includes('☒') && !again.codes.includes('pdfCoveredText'));
    const changed = await drawn(true, false);
    assert.ok(changed.content.includes('☐') && !changed.content.includes('☒') && changed.codes.includes('pdfCoveredText'));
});

test('lines and boxes stay where a color painted later only meets them, or something lies across them', async () => {
    const [xs, ys] = [[72, 230, 523], [200, 220, 240, 260]];
    const rows = [['Ad', 'Ayla'], ['Soyad', 'Deneme'], ['Kent', 'Ankara']];
    const cases = {
        'cells colored after their lines, up to them and just over them': page => {
            page.table(xs, ys, []);
            rows.forEach((_, i) => page.fill(71.6, ys[i] - 0.4, 230.4, ys[i + 1] + 0.4, '1 1 1').fill(230, ys[i], 523, ys[i + 1], '0.9 0.9 0.9'));
            rows.forEach(([name, value], i) => page.text(77, ys[i] + 15, name).text(235, ys[i] + 15, value));
        },
        'a white ground under the table': page => page.fill(60, 190, 530, 270, '1 1 1').table(xs, ys, rows),
        'a bar across a line': page => page.table(xs, ys, rows).fill(180, 224, 300, 236, '0 0 0'),
        'a marker that is seen through': page => page.table(xs, ys, rows).raw('q /Pale gs').fill(60, 190, 530, 270, '1 1 0').raw('Q')
    };
    for (const [name, draw] of Object.entries(cases)) {
        const page = letterPage();
        draw(page);
        const { parsed } = await convert(page);
        const [table] = parsed.elements.filter(({ type }) => type === 'table');
        assert.ok(table && table.rows.length === 3 && Array.from(table.rows).every(({ cells }) => cells.length === 2), name);
    }
    // A box made of a black square with a smaller white one on it
    const page = letterPage().fill(80, 191, 90, 201, '0 0 0').fill(81, 192, 89, 200, '1 1 1').text(100, 200, 'Evet');
    assert.match((await convert(page)).content, /☐.?Evet/);
});

test('names blacked out one under another are bars in their lines; bars from an axis are a chart', async () => {
    const parties = [['Kiraya veren', 95], ['Kiracı', 140], ['Kefil', 70], ['Tanık', 118]];
    const draw = (page, color = '0 0 0') => parties.forEach(([name, width], i) => page.text(72, 200 + i * 20, name).fill(160, 190 + i * 20, 160 + width, 203 + i * 20, color));
    for (const color of ['0 0 0', '0.3 0.3 0.3']) {
        const page = letterPage();
        draw(page, color);
        const { parsed, drawn } = await convert(page);
        assert.equal(drawn.length, 0);
        for (const [name] of parties) assert.ok(texts(parsed.elements).some(text => new RegExp(`^${name}[ →]?█{5,}$`).test(text)), texts(parsed.elements).join('\n'));
    }
    const chart = letterPage().line(160, 180, 160, 270);
    draw(chart);
    const { drawn, content } = await convert(chart);
    assert.equal(drawn.length, 1);
    assert.ok(!content.includes('█'));
});

test('a bar in a cell shows whatever part of the cell it covers, as blocks or as its color', async () => {
    for (const width of [40, 80, 100, 120, 130, 140, 150, 158]) {
        const page = letterPage().table([72, 232, 392], [180, 200, 220, 240], [['', 'Birinci pay'], ['', 'İkinci pay'], ['', 'Üçüncü pay']]);
        page.fill(73, 203, 73 + width, 217, '0 0 0');
        const { parsed, content } = await convert(page);
        const [table] = parsed.elements.filter(({ type }) => type === 'table');
        assert.ok(content.includes('█') || table.rows[1].cells[0].bgColor, `${width} pt wide`);
    }
});

test('a table shaded cell by cell takes little longer than one with colorless cells', async () => {
    const table = isShaded => {
        const page = new PdfPage();
        const [xs, ys] = [Array.from({ length: 21 }, (_, i) => 40 + i * 25), Array.from({ length: 41 }, (_, i) => 40 + i * 18)];
        const rows = ys.slice(1).map((y, i) => xs.slice(1).map((x, j) => `${i % 10}${j % 10}7`));
        for (let i = 0; isShaded && i < rows.length; i++) for (let j = 0; j < rows[i].length; j++) page.fill(xs[j], ys[i], xs[j + 1], ys[i + 1], '0.9 0.9 0.8');
        return buildPdf([page.table(xs, ys, rows, { size: 7 })]);
    };
    const took = async pdf => {
        const started = process.cpuUsage();
        assert.equal((await convertPdf(pdf)).parsed.elements.filter(({ type }) => type === 'table').length, 1);
        const { user, system } = process.cpuUsage(started);
        return (user + system) / 1000;
    };
    const [shaded, plain] = [table(true), table(false)];
    await took(plain);
    const usual = await took(plain);
    const own = await took(shaded);
    assert.ok(own < usual * 5 + 1000, `${Math.round(own)} ms, ${Math.round(usual)} without colors`);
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

/** A letter drawn as a shape on a baseline: a slanted sign as high as a capital, or a comma */
const glyph = (page, x, y, { width = 5, height = 8 } = {}) => shape(page, [[x, y - height], [x + width, y - height], [x + width * 0.4, y], [x + width * 0.1, y]], { close: true, operator: 'f' });

test('a digit drawn as a shape is written as a picture, alone and among words drawn so', async () => {
    const alone = letterPage();
    alone.text(72, 300, 'Kira bedeli:');
    glyph(alone, 150, 300);
    const [{ box }] = (await convert(alone)).drawn;
    assert.ok(box.x0 <= 150 && box.x1 >= 155, JSON.stringify(box));
    // "Madde 7 uyar," with an l at its end, which is as thin as a line
    const line = letterPage();
    for (const x of [72, 77, 82, 87, 95, 104, 109, 114]) glyph(line, x, 300);
    glyph(line, 120, 302, { width: 1.5, height: 3 });
    line.fill(124, 291, 125.2, 300, '0 0 0');
    // "yer ll" in small letters: two straight strokes after a space
    for (const x of [297, 301, 305]) glyph(line, x, 300, { width: 3.6, height: 4 });
    for (const x of [311, 313]) line.fill(x, 294, x + 0.8, 300, '0 0 0');
    // Another line under it, and a column further on
    for (const x of [72, 77, 82, 87, 200, 205, 210]) glyph(line, x, 316);
    const { drawn, codes } = await convert(line);
    assert.deepEqual(drawn.map(({ box: own }) => [Math.round(own.x0), Math.round(own.x1)]).sort((a, b) => a[0] - b[0] || a[1] - b[1]), [[72, 92], [72, 125], [200, 215], [297, 314]]);
    assert.ok(!codes.includes('pdfDrawings'));
});

test('digits drawn as shapes in lines one under the other each stay in their own line', async () => {
    const page = letterPage();
    for (let i = 0; i < 8; i++) {
        page.text(72, 300 + i * 15, 'Kalem').text(120, 300 + i * 15, 'adet');
        glyph(page, 108, 300 + i * 15);
    }
    const { drawn, codes } = await convert(page);
    assert.deepEqual(drawn.map(({ box }) => Math.round(box.y1)), [0, 1, 2, 3, 4, 5, 6, 7].map(i => 300 + i * 15));
    assert.ok(!codes.includes('pdfDrawings'));
});

test('small letters drawn as shapes, thin ones and dashes too, are kept', async () => {
    // "1/4" of 8 points: each sign is thinner than 3 points, and the whole narrower than 10
    const page = letterPage().text(72, 300, 'Oran:', { size: 8 });
    shape(page, [[100, 295.5], [101.5, 294.6], [101.5, 299.6], [102.6, 300], [100, 300], [100.9, 299.6], [100.9, 295.6]], { close: true, operator: 'f' });
    shape(page, [[104.6, 294.6], [105.1, 294.6], [103.4, 300], [102.9, 300]], { close: true, operator: 'f' });
    shape(page, [[108, 294.6], [108.7, 294.6], [108.7, 300], [108, 300], [108, 298.7], [105.6, 298.7], [105.6, 298.2]], { close: true, operator: 'f' });
    const [{ box }] = (await convert(page)).drawn;
    assert.ok(box.x0 <= 100 && box.x1 >= 108.6, JSON.stringify(box));
    // "- 7 -", as a page's number can be: the dashes a space away
    const dashes = letterPage().text(72, 300, 'Sayfa');
    glyph(dashes, 118, 300);
    dashes.fill(111, 296.6, 114.4, 297.6, '0 0 0').fill(126.6, 296.6, 130, 297.6, '0 0 0');
    const [{ box: whole }] = (await convert(dashes)).drawn;
    assert.ok(whole.x0 <= 111 && whole.x1 >= 129.9, JSON.stringify(whole));
});

test('the short borders of a low row, their ends cut slanting, stay the table\'s lines', async () => {
    const page = letterPage();
    // As browsers draw borders of different colors: each side of a cell an area of its own
    for (let row = 0; row < 3; row++) {
        for (const x of [72, 172]) {
            const [y0, y1] = [300 + row * 10, 310 + row * 10];
            shape(page, [[x, y0], [x + 2, y0 + 2], [x + 2, y1 - 2], [x, y1]], { close: true, operator: 'f' });
            shape(page, [[x + 100, y0], [x + 98, y0 + 2], [x + 98, y1 - 2], [x + 100, y1]], { close: true, operator: 'f' });
            shape(page, [[x, y0], [x + 100, y0], [x + 98, y0 + 2], [x + 2, y0 + 2]], { close: true, operator: 'f' });
            shape(page, [[x, y1], [x + 100, y1], [x + 98, y1 - 2], [x + 2, y1 - 2]], { close: true, operator: 'f' });
            page.text(x + 6, y1 - 3, `Kalem ${row}`, { size: 6 });
        }
    }
    const { parsed, drawn } = await convert(page);
    assert.equal(drawn.length, 0);
    assert.equal(parsed.elements.filter(({ type }) => type === 'table').length, 1);
});

test('an ornament in the page\'s margin isn\'t put into the line it happens to be level with', async () => {
    const page = letterPage();
    for (let y = 60; y < 800; y += 12) {
        glyph(page, 20, y);
        glyph(page, 570, y);
    }
    const { parsed, drawn } = await convert(page);
    assert.equal(drawn.length, 0);
    assert.deepEqual(texts(parsed.elements), texts((await convert(letterPage())).parsed.elements));
});

test('a shape the size of a letter that stands with no text is left out with a note', async () => {
    const page = letterPage();
    glyph(page, 300, 420.5);
    const { drawn, codes } = await convert(page);
    assert.equal(drawn.length, 0);
    assert.ok(codes.includes('pdfDrawings'));
});

test('page numbers drawn as shapes leave the footer they are level with as it is', async () => {
    const pages = [1, 2, 3].map(number => {
        const page = new PdfPage();
        page.paragraph(80, `${['Birinci', 'İkinci', 'Üçüncü'][number - 1]} sayfada anlatılan olay.`);
        page.text(72, 800, 'Adres: Örnek Sokak 5 Ankara');
        for (let i = 0; i <= number; i++) glyph(page, 300 + i * 5, 800);
        return page;
    });
    // Each its own picture
    const { parsed, codes } = await convert(pages, { drawAs: number => Buffer.from(`picture ${number}`).toString('base64') });
    assert.ok(codes.includes('pdfHeadersFooters'));
    assert.equal(texts(parsed.footer).join(''), 'Adres: Örnek Sokak 5 Ankara');
    assert.equal(imagesOf(parsed.elements).length, 3);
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

/** Whether a page still gives away a name it hides, and the line it stood in */
async function hiddenIn(page) {
    const { parsed, xml, codes } = await convert(page);
    assert.ok(!xml.includes('Gizlenen'), texts(parsed.elements).join('|'));
    assert.ok(codes.includes('pdfCoveredText'));
    return { lines: texts(parsed.elements), images: imagesOf(parsed.elements).length };
}
const witness = () => letterPage().text(72, 200, 'Tanık').text(140, 200, 'Gizlenen Ad').text(230, 200, 'dinlendi');

test('text hidden in other ways than under one plain bar isn\'t given away either', async () => {
    const isBar = ({ lines, images }) => {
        assert.ok(lines.some(line => /^Tanık.*█+.*dinlendi$/.test(line)), lines.join('|'));
        assert.equal(images, 0);
        assert.ok(!lines.includes('<table>'));
    };
    // A marker that lets some of the text through, drawn over it again and again
    const marker = witness();
    for (let i = 0; i < 25; i++) marker.raw(`q /Pale gs 0 0 0 rg 138 ${marker.height - 204} 70 15 re f Q`);
    isBar(await hiddenIn(marker));
    // Thin lines side by side
    const lines = witness();
    for (let y = 189; y < 204; y += 1.5) lines.line(138, y, 208, y, 2);
    isBar(await hiddenIn(lines));
    // Black letters on a black area painted before them
    const same = letterPage().fill(138, 189, 208, 204, '0 0 0').text(72, 200, 'Tanık').text(140, 200, 'Gizlenen Ad').text(230, 200, 'dinlendi');
    isBar(await hiddenIn(same));
    // A bar with an outline, which isn't a table of its own
    isBar(await hiddenIn(witness().raw(`q 0 0 0 rg 0 0 0 RG 1 w 138 ${842 - 204} 70 15 re B Q`)));
    // A bar that isn't quite a rectangle
    isBar(await hiddenIn(shape(witness(), [[137, 190], [170, 188], [210, 190], [210, 205], [170, 206], [137, 204]], { operator: 'f' })));
});

test('a stencil painted over text hides it where it is solid', async () => {
    const stencil = (page, x, width, bytes) => page.raw(`q 0 0 0 rg ${width} 0 0 15 ${x} ${page.height - 204} cm BI /W 8 /H 8 /IM true /BPC 1 ID ${bytes} EI Q`);
    const { lines } = await hiddenIn(stencil(witness(), 138, 70, '\x00'.repeat(8)));
    assert.ok(lines.some(line => line.includes('[image]')));
    const { xml } = await convert(stencil(witness(), 138, 70, '\x7F\xBF\xDF\xEF\xF7\xFB\xFD\xFE'));
    assert.ok(xml.includes('Gizlenen Ad'));
});

test('several blacked out lines are blocks, without a picture of the bar beside them', async () => {
    const page = letterPage();
    for (let i = 0; i < 4; i++) page.text(72, 200 + i * 18, 'Gizlenen bir satır daha');
    const { lines, images } = await hiddenIn(page.fill(70, 187, 230, 260, '0 0 0'));
    assert.equal(lines.filter(line => /^█+$/.test(line)).length, 4);
    assert.equal(images, 0);
});

test('table borders drawn as thin areas hide no letters, nor does text painted twice get a note', async () => {
    const page = letterPage().text(74, 200, 'Uzunca bir hücre metni taşar');
    for (let x = 72; x < 210; x += 3.1) page.fill(x, 185, x + 0.5, 215, '0 0 0');
    page.text(72, 300, 'Karar özeti').fill(70, 285, 200, 305, '0.9 0.9 0.9').text(72, 300, 'Karar özeti');
    const { parsed, codes } = await convert(page);
    assert.ok(texts(parsed.elements).some(text => text.includes('Uzunca bir hücre metni taşar')), texts(parsed.elements).join('|'));
    assert.equal(texts(parsed.elements).filter(text => text === 'Karar özeti').length, 1);
    assert.ok(!codes.includes('pdfCoveredText'));
});

test('a faint scan stays a picture; a pale emblem behind a short letter doesn\'t make it one', async () => {
    const footer = 'Bu belge güvenli elektronik imza ile imzalanmıştır. Evrak doğrulama kodu ABCD-1234-EFGH, adres ornek.example';
    const faint = await convert(scan(new PdfPage(), { gray: (column, row) => (written(column, row) === 20 ? 170 : 250) }).text(40, 815, footer, { size: 8 }));
    assert.deepEqual(texts(faint.parsed.elements), ['[image]']);
    assert.ok(faint.codes.includes('pdfScannedPages'));
    const letter = scan(new PdfPage(), { gray: (column, row) => (Math.abs(Math.hypot(column - 60, row - 85) - 30) < 3 ? 210 : 255) });
    letter.paragraph(100, BODY);
    letter.paragraph(200, BODY);
    const { parsed, codes } = await convert(letter);
    assert.equal(imagesOf(parsed.elements).length, 0);
    assert.ok(codes.includes('pdfDrawings') && !codes.includes('pdfScannedPages'));
});

test('light text on a picture that can\'t be read isn\'t written white on white', async () => {
    const page = letterPage().picture(60, 150, 540, 400, { isBroken: true }).text(72, 200, 'Koyu zemindeki beyaz yazı', { color: '1 1 1' });
    const { parsed, codes } = await convert(page);
    const run = parsed.elements.flatMap(element => element.runs || []).find(({ text = '' }) => text.includes('Koyu zemindeki'));
    assert.ok(run && !run.color, JSON.stringify(run));
    assert.ok(codes.includes('pdfLostPictures'));
});

test('lines drawn over a part of a picture to hide it are drawn with it', async () => {
    const page = letterPage().picture(100, 250, 300, 450, { gray: written });
    for (let y = 300; y < 330; y += 1.5) page.line(90, y, 320, y, 2);
    assert.equal((await convert(page)).drawn[0].written.size, 0);
    // One line that goes on past it isn't its own
    const { drawn } = await convert(letterPage().picture(100, 250, 300, 450, { gray: written }).line(90, 300, 320, 300, 1));
    assert.equal(drawn[0].written.size, 1);
});

test('an O among letters drawn as shapes isn\'t a choice button', async () => {
    const page = letterPage();
    for (let i = 0; i < 4; i++) {
        circle(page, 100 + i * 32, 45, 6, { operator: 'S' });
        shape(page, [[112 + i * 32, 39], [115 + i * 32, 51], [118 + i * 32, 39], [121 + i * 32, 39], [116 + i * 32, 52], [110 + i * 32, 39]], { operator: 'f' });
    }
    const { xml, parsed } = await convert(page);
    assert.ok(!/[○◉]/.test(xml), texts(parsed.elements).join('|'));
    assert.ok(imagesOf(parsed.elements).length > 0);
});

const EDGE_LINE = 'Bu evrak elektronik imza ile imzalanmıştır. Doğrulama kodu ABCD-1234-EFGH, adres ornek.example';

test('a line along the edge of a page doesn\'t turn a scan or a short last page', async () => {
    for (const [x, y, angle] of [[20, 700, 90], [580, 150, -90]]) {
        const scanned = await convert(scan(new PdfPage()).text(x, y, EDGE_LINE, { size: 8, angle }));
        assert.equal(scanned.drawn[0].rotation, 0);
        assert.ok(scanned.drawn[0].box.x1 < scanned.drawn[0].box.y1);

        const closing = new PdfPage().text(72, 100, 'Arz ederiz.').text(380, 160, 'Av. Ad Soyad').text(x, y, EDGE_LINE, { size: 8, angle });
        const { parsed, codes } = await convert([letterPage(), closing]);
        for (const text of ['Arz ederiz.', 'Av. Ad Soyad']) assert.ok(texts(parsed.elements).includes(text), texts(parsed.elements).join('|'));
        assert.ok(codes.includes('pdfRotatedText') && !codes.includes('pdfPageSetup'));
    }
    // Several lines of small print, the last a little further in
    const edge = page => [45, 57, 69].reduce((own, x) => own.text(x, 700, EDGE_LINE, { size: 8, angle: 90 }), page);
    assert.equal((await convert(edge(scan(new PdfPage())))).drawn[0].rotation, 0);
    const { parsed } = await convert(edge(new PdfPage().text(90, 100, 'Arz ederiz.')));
    assert.deepEqual(texts(parsed.elements), ['Arz ederiz.']);
});

test('a page printed sideways is still turned, with an upright page number and a line along its edge', async () => {
    const page = new PdfPage().text(290, 820, '4').text(20, 700, EDGE_LINE, { size: 8, angle: 90 });
    for (let i = 0; i < 5; i++) page.text(120 + i * 60, 700, 'Yan basılmış satır', { angle: 90 });
    const { parsed } = await convert(page);
    assert.equal(texts(parsed.elements).filter(text => text === 'Yan basılmış satır').length, 5, texts(parsed.elements).join('|'));
    const title = await convert(new PdfPage().text(72, 600, 'EK-1 KEŞİF KROKİSİ', { angle: 90, size: 14 }));
    assert.deepEqual(texts(title.parsed.elements), ['EK-1 KEŞİF KROKİSİ']);
});

test('a picture is drawn with what hides a part of it on the screen, though it may not print', async () => {
    const drawnWith = async flags => (await convert(letterPage().picture(100, 200, 300, 350)
        .annotate(`/Subtype /Highlight /Rect [100 540 300 600] /QuadPoints [100 600 300 600 100 540 300 540] /C [0 0 0] /F ${flags}`))).drawn[0];
    assert.equal((await drawnWith(0)).unprinted, true);
    assert.equal((await drawnWith(4)).unprinted, false);
    // One that is hidden changes nothing
    assert.equal((await drawnWith(2)).unprinted, false);
    // With the layers as the page was read
    assert.equal(typeof (await drawnWith(4)).layers.isVisible, 'function');
});

test('blocks typed over a picture are drawn on it, and only there unless they are in a line of text', async () => {
    const grey = { gray: () => 230 };
    const blocks = Array(12).fill(numberOf('█'));
    const { font, objects } = compositeFont(Object.fromEntries(Array.from('█Tutanak ', letter => [numberOf(letter), letter])));
    const typed = draw => {
        const page = letterPage();
        draw(page);
        return convertPdf(buildPdf([page], { fonts: { C: font }, objects }));
    };
    const over = await typed(page => page.picture(100, 200, 300, 350, grey).codes(110, 280, blocks));
    assert.equal(over.drawn[0].blocks.length, 12);
    assert.ok(over.drawn[0].blocks.every(({ isAlone }) => isAlone));
    assert.ok(!over.content.includes('█'));
    // In one piece with other letters
    const mixed = await typed(page => page.picture(100, 200, 300, 350, grey).codes(110, 280, [...numbersOf('Tutanak '), ...blocks]));
    assert.equal(mixed.drawn[0].blocks.length, 12);
    assert.ok(mixed.drawn[0].blocks.every(({ isAlone }) => !isAlone));
    assert.ok(mixed.content.includes('█'));
    // Under the picture, or beside it
    for (const draw of [page => page.codes(110, 280, blocks).picture(100, 200, 300, 350, grey), page => page.picture(100, 200, 300, 350, grey).codes(320, 280, blocks)]) {
        assert.equal((await typed(draw)).drawn[0].blocks.length, 0);
    }
});

test('text crossed out by hand is struck through; what a line only passes, or a ring goes around, is reported', async () => {
    const pen = (page, ...points) => shape(page, points, { operator: 'S', color: '1 0 0 RG' });
    const struck = async draw => {
        const page = letterPage();
        page.text(72, 200, 'Talep edilen bedel: 4500 TL kabul edildi');
        draw(page);
        const result = await convert(page);
        return { ...result, struck: result.parsed.elements.flatMap(({ runs }) => runs || []).filter(({ strike }) => strike).map(({ text }) => text).join(''), images: imagesOf(result.parsed.elements).length };
    };
    // '4500 TL' stands from 180 to 219
    const from = 72 + widthOf('Talep edilen bedel: ', 12);
    const to = from + widthOf('4500 TL', 12);
    const crossed = {
        'nearly level': page => pen(page, [from - 1, 197], [to + 1, 195.5]),
        slanted: page => pen(page, [from - 1, 201], [to + 1, 191]),
        cross: page => pen(pen(page, [from, 202], [to, 190]), [from, 190], [to, 202]),
        zigzag: page => pen(page, ...Array.from({ length: 9 }, (_, i) => [from + (to - from) * i / 8, i % 2 ? 192 : 200]))
    };
    for (const [name, draw] of Object.entries(crossed)) {
        const result = await struck(draw);
        assert.equal(result.struck.trim(), '4500 TL', name);
        assert.equal(result.images, 0, name);
        assert.deepEqual(Array.from(result.parsed.findings.find(({ code }) => code === 'pdfCrossedText').examples), ['4500 TL'], name);
    }
    const ring = await struck(page => page.raw(`q 1 0 0 RG 1 w ${from - 6} ${page.height - 196} m ${from - 6} ${page.height - 182} ${to + 6} ${page.height - 182} ${to + 6} ${page.height - 196} c ` +
        `${to + 6} ${page.height - 210} ${from - 6} ${page.height - 210} ${from - 6} ${page.height - 196} c S Q`));
    assert.equal(ring.struck, '');
    assert.equal(ring.images, 1);
    assert.deepEqual(Array.from(ring.parsed.findings.find(({ code }) => code === 'pdfCrossedText').examples), ['4500 TL']);
});

test('a signature over a name, a line under it, one of a chart and the diagonal of an empty cell cross nothing out', async () => {
    const cases = {
        signature: page => page.raw(`q 0 0 0.6 RG 1 w 70 ${page.height - 205} m 90 ${page.height - 170} 100 ${page.height - 230} 120 ${page.height - 190} c 130 ${page.height - 180} 140 ${page.height - 215} 165 ${page.height - 192} c S Q`),
        // As signature pads write it, each straight piece a path of its own
        pieces: page => Array.from({ length: 14 }, (_, i) => [70 + i * 7, 196 + (i % 2 ? -9 : 6)])
            .forEach((point, i, points) => i > 0 && shape(page, [points[i - 1], point], { operator: 'S' })),
        chart: page => shape(page.text(250, 200, '100').text(350, 199, '110'), [[240, 197], [420, 194]], { operator: 'S' }),
        under: page => shape(page, [[72, 203.5], [140, 202.5]], { operator: 'S' }),
        diagonal: page => shape(page.table([72, 250, 450], [240, 280], [['Ad', '']]), [[250, 240], [450, 280]], { operator: 'S' })
    };
    for (const [name, draw] of Object.entries(cases)) {
        const page = letterPage();
        page.text(72, 200, 'Selin Denemeci');
        draw(page);
        const { parsed, content, codes } = await convert(page);
        assert.ok(content.includes('Selin Denemeci'), name);
        assert.equal(codes.includes('pdfCrossedText'), name === 'chart', name);
        assert.ok(!parsed.elements.some(({ runs }) => (runs || []).some(({ strike }) => strike)), name);
    }
});

const ROW_EDGES = [150, 180, 210];
const cellTexts = parsed => Array.from(parsed.elements.find(({ type }) => type === 'table').rows, row => Array.from(row.cells, cell => texts(cell.paragraphs || cell.content).join('').replace(/→/g, '')));

test('a small cross or tick of two strokes in a form is written as a character', async () => {
    const page = letterPage().table([72, 300, 380, 460], ROW_EDGES, [['Belge eklendi', '', ''], ['Harç yatırıldı', '', '']]);
    shape(shape(page, [[336, 161], [344, 169]], { operator: 'S' }), [[336, 169], [344, 161]], { operator: 'S' });
    shape(page, [[416, 195], [418, 198], [423, 190]], { operator: 'S' });
    // Specks and an arrow's head away from all text are no marks
    shape(shape(page, [[300, 400], [305, 405]], { operator: 'S' }), [[300, 405], [305, 400]], { operator: 'S' });
    // Nor is the arrow of a list to choose from
    shape(page.text(72, 300, 'Seçiniz'), [[112, 294], [116, 298], [120, 294]], { operator: 'S' });
    const { parsed, codes } = await convert(page);
    assert.deepEqual(cellTexts(parsed), [['Belge eklendi', 'X', ''], ['Harç yatırıldı', '', '✓']]);
    assert.ok(texts(parsed.elements).includes('Seçiniz'), texts(parsed.elements).join('|'));
    assert.ok(codes.includes('pdfDrawings'));
});

test('oblong check boxes in a table\'s cells are read, empty and crossed; fields and digit boxes aren\'t', async () => {
    const oblong = (page, x, y, width = 22, height = 12) => shape(page, [[x, y], [x + width, y], [x + width, y + height], [x, y + height]], { close: true, operator: 'S', width: 0.7 });
    const form = () => letterPage().table([72, 300, 380, 460], ROW_EDGES, [['Belge eklendi', '', ''], ['Harç yatırıldı', '', '']]);
    const page = form();
    for (const y of [159, 189]) oblong(oblong(page, 329, y), 409, y);
    shape(shape(page, [[336, 161], [344, 169]], { operator: 'S' }), [[336, 169], [344, 161]], { operator: 'S' });
    assert.deepEqual(cellTexts((await convert(page)).parsed), [['Belge eklendi', '☒', '☐'], ['Harç yatırıldı', '☐', '☐']]);
    const single = await convert(oblong(form(), 329, 159));
    assert.ok(!single.content.includes('☐'));
    const digits = form();
    for (const x of [306, 328, 350]) oblong(oblong(digits, x, 159), x, 189);
    assert.ok(!(await convert(digits)).content.includes('☐'));
});

test('photos in the rows of a table stay apart; the strips of a scan are one picture', async () => {
    const photo = tone => ({ columns: 30, rows: 30, gray: (x, y) => (tone + x * 3 + y * 2) % 256 });
    const page = letterPage().table([72, 280, 480], [200, 300.5, 401, 501.5], [['', ''], ['', ''], ['', '']]);
    for (const [row, tone] of [20, 90, 160].entries()) page.picture(80, 200.3 + row * 100.5, 270, 300.2 + row * 100.5, photo(tone));
    const rows = (await convert(page)).parsed.elements.find(({ type }) => type === 'table').rows;
    assert.deepEqual(Array.from(rows, ({ cells }) => imagesOf(cells[0].paragraphs || cells[0].content).length), [1, 1, 1]);
    // Without lines between them, by what they show
    const loose = letterPage();
    for (const row of [0, 1, 2]) loose.picture(80, 200 + row * 100.05, 270, 300 + row * 100.05, { columns: 30, rows: 30, gray: (x, y) => (y < 15 ? 30 : 230) });
    assert.equal((await convert(loose)).drawn.length, 3);
    const strips = letterPage();
    for (let i = 0; i < 6; i++) strips.picture(80, 200 + i * 20, 270, 220 + i * 20, { columns: 60, rows: 10, gray: (x, y) => 60 + x + i * 10 + y });
    assert.equal((await convert(strips)).drawn.length, 1);
});

test('a scanned sheet with only a signature on it stays a picture under a printed line at its edge', async () => {
    const signed = (dark, line = 812) => {
        const page = new PdfPage();
        const stroke = (column, row) => (row > 90 && row < 98 && column > 60 && column < 90 && (column + row) % 4 === 0 ? dark : 250);
        page.picture(0, 0, page.width, page.height, { columns: 120, rows: 170, gray: stroke });
        return page.text(60, line, 'Bu belge güvenli elektronik imza ile imzalanmıştır. Kod: AB12-CD34-EF56-GH78', { size: 9 });
    };
    for (const dark of [40, 190]) {
        const { codes, drawn } = await convert(signed(dark));
        assert.ok(codes.includes('pdfScannedPages') && drawn[0].isPage, String(dark));
    }
    // An empty sheet, and a line that is no margin's
    for (const page of [signed(250), signed(190, 300)]) assert.ok(!(await convert(page)).codes.includes('pdfScannedPages'));
});

test('a pen\'s wavering lines cross text out too, a highlighter doesn\'t, and one letter or a page is only reported', async () => {
    const run = async draw => {
        const page = letterPage();
        page.text(72, 200, 'Kiracı: Selin Denemeci').text(72, 230, 'E / H');
        draw(page);
        const { parsed } = await convert(page);
        const crossed = parsed.findings.find(({ code }) => code === 'pdfCrossedText');
        return {
            struck: parsed.elements.flatMap(({ runs }) => runs || []).filter(({ strike }) => strike).map(({ text }) => text).join('').trim(),
            noted: crossed ? Array.from(crossed.examples) : [], images: imagesOf(parsed.elements).length
        };
    };
    const line = (page, x0, y0, x1, y1, more = {}) => shape(page, [[x0, y0], [x1, y1]], { operator: 'S', ...more });
    const wavering = [[72, 199], [100, 198.2], [130, 196], [150, 195.4], [170, 193], [198, 192]];
    const name = 'Kiracı: Selin Denemeci';
    assert.equal((await run(page => shape(page, wavering, { operator: 'S' }))).struck, name);
    // With curves, and another across it
    const curves = await run(page => page.raw(`q 0 G 1 w 72 ${page.height - 199} m 100 ${page.height - 196} 140 ${page.height - 195} 198 ${page.height - 191} c S ` +
        `72 ${page.height - 191} m 100 ${page.height - 193} 140 ${page.height - 197} 198 ${page.height - 200} c S Q`));
    assert.equal(curves.struck, name);
    for (const more of [{ width: 9, color: '0 1 0 RG' }, { width: 2, color: '1 1 0 RG' }]) assert.equal((await run(page => line(page, 72, 199, 180, 193, more))).struck, '');
    // Under the name, though its end runs into the last letters
    assert.equal((await run(page => line(page, 72, 201, 180, 196))).struck, '');
    const letter = await run(page => line(line(page, 70, 231, 79, 222), 70, 222, 79, 231));
    assert.deepEqual([letter.struck, letter.noted, letter.images], ['', ['E'], 1]);
    const steep = await run(page => {
        for (let i = 0; i < 12; i++) page.text(72, 300 + i * 16, 'Bu satır da geçersizdir');
        line(page, 72, 490, 190, 280);
    });
    assert.equal(steep.struck, '');
    assert.equal(steep.noted.length, 1);
});

test('a mark drawn over a box that is a character ticks it', async () => {
    const { font, objects } = compositeFont({ 300: '☐' }, { widths: { 300: 800 } });
    const form = () => letterPage().codes(72, 200, [300]).text(86, 200, 'Evet').codes(130, 200, [300]).text(144, 200, 'Hayır');
    const read = async page => texts((await convertPdf(buildPdf([page], { fonts: { C: font }, objects }))).parsed.elements).find(text => text.includes('Hayır')).replace(/[→ ]/g, '');
    assert.equal(await read(form()), '☐Evet☐Hayır');
    for (const grow of [0, 2]) {
        const [x0, y0, x1, y1] = [73 - grow, 191 - grow, 81 + grow, 200 + grow];
        assert.equal(await read(shape(shape(form(), [[x0, y0], [x1, y1]], { operator: 'S' }), [[x0, y1], [x1, y0]], { operator: 'S' })), '☒Evet☐Hayır');
    }
    assert.equal(await read(shape(form(), [[131, 195], [134, 200], [143, 188]], { operator: 'S' })), '☐Evet☑Hayır');
});

test('photos in a grid stay apart and are each there once; the bands of a scan and the tiles of a photo are one', async () => {
    const photo = tone => ({ columns: 30, rows: 30, gray: (x, y) => (tone + x * 3 + y * 2) % 256 });
    for (const gap of [0.05, 0.6]) {
        const page = letterPage();
        for (const row of [0, 1]) for (const column of [0, 1]) page.picture(80 + column * (150 + gap), 200 + row * (100 + gap), 230 + column * (150 + gap), 300 + row * (100 + gap), photo(90 * row + 50 * column));
        assert.equal((await convert(page)).drawn.length, 4, String(gap));
    }
    const bands = new PdfPage();
    for (const i of [0, 1, 2]) bands.picture(0, i * 280.6, bands.width, (i + 1) * 280.6 - 0.05, { columns: 120, rows: 57, gray: (column, row) => written(column, row + i * 57) });
    const { codes, drawn } = await convert(bands);
    assert.ok(codes.includes('pdfScannedPages'));
    assert.equal(drawn.length, 1);
    // Whose neighboring pixels differ as much everywhere
    const leaves = letterPage();
    for (const row of [0, 1]) leaves.picture(80, 200 + row * 150.05, 230, 350 + row * 150.05, { columns: 100, rows: 100, gray: (x, y) => ((x * 7919 + (y + row * 100) * 104729) % 251) });
    assert.equal((await convert(leaves)).drawn.length, 1);
});

test('oblong boxes like one with a value typed in it are fields, not check boxes', async () => {
    const page = letterPage().table([72, 300, 380, 460], ROW_EDGES, [['Oda sayısı', '', ''], ['Kat sayısı', '', '']]);
    for (const y of [159, 189]) for (const x of [329, 409]) shape(page, [[x, y], [x + 22, y], [x + 22, y + 12], [x, y + 12]], { close: true, operator: 'S', width: 0.7 });
    const { content } = await convert(page.text(334, 169, '12', { size: 9 }));
    assert.ok(content.includes('12') && !content.includes('☐'), content);
});
