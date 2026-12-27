const { test } = require('node:test');
const assert = require('node:assert/strict');
const { assertOffsetsInBounds, loadConverter } = require('./helpers');
const { PdfPage, buildPdf, convertPdf, loadLibrary } = require('./helpers/pdf');

// PDF → UDF: a PDF holds only letters, lines and pictures at positions, so these check what the
// parser works out from them, on small PDFs written in memory and read by the page's own pdf.js

const LONG = 'Davalı şirketin ığdır şubesinden alınan belgeler incelenmiş ve sözleşmenin feshine ilişkin ihtarnamenin ' +
    'süresinde gönderilmediği anlaşılmıştır; bu nedenle işbu davanın açılması zorunlu olmuştur.';

const plain = value => JSON.parse(JSON.stringify(value));
/** A paragraph's text, tabs as → */
const textOf = paragraph => paragraph.runs.map(run => (run.type === 'tab' ? '→' : run.type === 'image' ? '[image]' : run.text)).join('');
const texts = elements => Array.from(elements, element => (element.type === 'paragraph' ? textOf(element) : `<${element.type}>`)).filter(text => text !== '');
const find = (parsed, start) => parsed.elements.find(element => element.type === 'paragraph' && textOf(element).startsWith(start));
const finding = (parsed, code) => plain(parsed.findings.find(entry => entry.code === code) || null);

test('lines wrapped by the page are joined into paragraphs, with their alignment and indent', async () => {
    const page = new PdfPage();
    page.centered(80, 'ÖRNEK İŞ MAHKEMESİ SAYIN HÂKİMLİĞİNE', { font: 'B' });
    let y = page.paragraph(120, LONG, { indent: 36, justify: true });
    y = page.paragraph(y, `İkinci paragraf: ${LONG}`, { indent: 36, justify: true });
    page.paragraph(y, 'Son paragraf kısadır.', { indent: 36 });
    page.right(523, y + 60, 'Davacı Vekili');
    page.right(523, y + 78, 'Av. Ad Soyad');

    const result = await convertPdf(buildPdf([page]));
    assertOffsetsInBounds(result);
    assert.deepEqual(texts(result.parsed.elements), ['ÖRNEK İŞ MAHKEMESİ SAYIN HÂKİMLİĞİNE', LONG, `İkinci paragraf: ${LONG}`,
        'Son paragraf kısadır.', 'Davacı Vekili', 'Av. Ad Soyad']);

    const title = find(result.parsed, 'ÖRNEK');
    assert.equal(title.alignment, 'center');
    assert.ok(title.runs.every(run => run.bold));
    const body = find(result.parsed, 'Davalı');
    assert.equal(body.alignment, 'justify');
    assert.ok(Math.abs(body.firstLineIndent - 36) <= 1, `first line indent ${body.firstLineIndent}`);
    assert.ok(body.lineSpacing > 1.2 && body.lineSpacing < 1.4, `line spacing ${body.lineSpacing}`);
    // A paragraph of one line is indented like the longer ones: by its first line
    const last = find(result.parsed, 'Son');
    assert.deepEqual([last.leftIndent || 0, Math.round(last.firstLineIndent)], [0, 36]);
    assert.equal(find(result.parsed, 'Av.').alignment, 'right');
    // Always said: a PDF's structure is worked out, not read
    assert.deepEqual(result.codes, ['pdfLayout']);
});

test('a ruled table becomes a table, with a merged cell and the text of a wrapped cell joined', async () => {
    const page = new PdfPage();
    page.text(72, 80, 'Alacak kalemleri aşağıdadır:');
    // The last row's first two cells have no line between them
    page.line(72, 100, 72, 180).line(272, 100, 272, 160).line(372, 100, 372, 180).line(472, 100, 472, 180);
    for (const y of [100, 120, 160, 180]) page.line(72, y, 472, y);
    page.text(77, 115, 'Kalem', { font: 'B' }).text(277, 115, 'Tarih', { font: 'B' }).text(377, 115, 'Tutar', { font: 'B' });
    page.text(77, 135, 'Asıl alacak ile sözleşmeye göre').text(77, 150, 'işlemiş faiz').text(277, 135, '01.01.2026').right(467, 135, '1.000,00');
    page.text(77, 175, 'TOPLAM').right(467, 175, '1.000,00');

    const result = await convertPdf(buildPdf([page]));
    assertOffsetsInBounds(result);
    const table = result.parsed.elements.find(element => element.type === 'table');
    const cells = table.rows.map(row => Array.from(row.cells, cell => Array.from(cell.paragraphs, textOf).join('|')));
    assert.deepEqual(plain(cells), [['Kalem', 'Tarih', 'Tutar'], ['Asıl alacak ile sözleşmeye göre işlemiş faiz', '01.01.2026', '1.000,00'], ['TOPLAM', '1.000,00']]);
    assert.equal(table.rows[2].cells[0].colspan, 2);
    assert.equal(table.rows[1].cells[2].paragraphs[0].alignment, 'right');
    assert.deepEqual(plain(table.columnWidths).map(Math.round), [200, 100, 100]);
    assert.equal(result.doc.querySelectorAll('table row').length, 3);
});

test('a table that goes on over the page is one table', async () => {
    const rows = from => Array.from({ length: 5 }, (_, i) => [`Kalem ${from + i}`, `${from + i}.000,00`]);
    const first = new PdfPage();
    first.table([72, 300, 500], [680, 700, 720, 740, 760, 780], rows(1));
    const second = new PdfPage();
    second.table([72, 300, 500], [72, 92, 112, 132, 152, 172], rows(6));
    second.text(72, 220, 'Tablodan sonraki metin.');
    const { parsed } = await convertPdf(buildPdf([first, second]));
    const tables = parsed.elements.filter(element => element.type === 'table');
    assert.equal(tables.length, 1);
    assert.equal(tables[0].rows.length, 10);
    assert.ok(!parsed.elements.some(element => element.type === 'pageBreak'));
});

test('labels and their text keep their columns with tab stops', async () => {
    const page = new PdfPage();
    [['DAVACI', 'Ad Soyad (T.C. Kimlik No: 00000000000)'], ['VEKİLİ', 'Av. Ad Soyad'], ['DAVALI', 'Örnek Ticaret Ltd. Şti.']].forEach(([label, text], i) => {
        page.text(72, 80 + i * 18, label, { font: 'B' }).text(170, 80 + i * 18, ':').text(185, 80 + i * 18, text);
    });
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(texts(parsed.elements), ['DAVACI→:→Ad Soyad (T.C. Kimlik No: 00000000000)', 'VEKİLİ→:→Av. Ad Soyad', 'DAVALI→:→Örnek Ticaret Ltd. Şti.']);
    assert.equal(find(parsed, 'VEKİLİ').leftIndent || 0, 0);
    const stops = plain(find(parsed, 'DAVACI').tabStops).map(stop => Math.round(stop.position));
    assert.deepEqual(stops, [98, 113]);
});

test('lines repeated on the pages become the header and footer, and page numbers are left out and reported', async () => {
    const pages = Array.from({ length: 3 }, (_, i) => {
        const page = new PdfPage();
        page.centered(40, 'ÖRNEK HUKUK BÜROSU', { size: 9 });
        page.paragraph(90, `Sayfanın ${['birinci', 'ikinci', 'üçüncü'][i]} metni. ${LONG}`, { indent: 36, justify: true });
        page.text(72, 790, 'Örnek Caddesi No: 0', { size: 9 });
        page.centered(810, `Sayfa ${i + 1} / 3`, { size: 9 });
        return page;
    });
    const result = await convertPdf(buildPdf(pages));
    assertOffsetsInBounds(result);
    assert.deepEqual(texts(result.parsed.header), ['ÖRNEK HUKUK BÜROSU']);
    assert.equal(result.parsed.header[0].alignment, 'center');
    assert.deepEqual(texts(result.parsed.footer), ['Örnek Caddesi No: 0']);
    assert.equal(result.content.split('ÖRNEK HUKUK BÜROSU').length - 1, 1, 'written once');
    assert.doesNotMatch(result.content, /Sayfa \d/);
    assert.deepEqual(finding(result.parsed, 'pdfPageNumbers').occurrences.map(({ example, location }) => [example, location.page]),
        [['Sayfa 1 / 3', 1], ['Sayfa 2 / 3', 2], ['Sayfa 3 / 3', 3]]);
    assert.ok(result.codes.includes('pdfHeadersFooters'));
});

test('a full line on a page that ends early isn\'t joined to the next page\'s paragraph', async () => {
    const line = 'davalı şirketin şubesinden alınan belgeler incelenmiş ve sözleşmenin feshine ilişkin ihtar';
    const { parsed } = await convertPdf(buildPdf([1, 2].map(() => new PdfPage().text(72, 200, line))));
    assert.deepEqual(texts(parsed.elements.filter(element => element.type === 'paragraph')), [line, line]);
    assert.equal(parsed.elements.filter(element => element.type === 'pageBreak').length, 1);
});

test('numbers that change from page to page but don\'t count the pages stay in the text', async () => {
    const make = lines => buildPdf(lines.map((line, i) => new PdfPage().text(72, 72, line).text(72, 300, `Gövde ${'abc'[i]}`)));
    for (const lines of [['Tutar: 1000 TL', 'Tutar: 2000 TL'], ['EK 1 belgesi', 'EK 2 belgesi']]) {
        const { content, codes } = await convertPdf(make(lines));
        for (const line of lines) assert.ok(content.includes(line), `${line}: ${content}`);
        assert.ok(!codes.includes('pdfPageNumbers'));
    }
    const { content } = await convertPdf(make(['Örnek Büro Sayfa 1 / 2', 'Örnek Büro Sayfa 2 / 2']));
    assert.doesNotMatch(content, /Sayfa/);
    assert.equal(content.split('Örnek Büro').length - 1, 1);
});

test('separate tables near the top of their pages stay separate, with all their rows', async () => {
    const make = last => new PdfPage().table([72, 300, 500], [72, 92, 112], [['Kira', '1.000,00'], [last, '5,00']]);
    const { parsed } = await convertPdf(buildPdf([make('Aidat'), make('Su')]));
    const tables = parsed.elements.filter(element => element.type === 'table');
    assert.deepEqual(plain(tables.map(table => table.rows.length)), [2, 2]);
    assert.ok(parsed.elements.some(element => element.type === 'pageBreak'));
});

test('column headings and totals repeated in tables stay in the tables, not in a header or footer', async () => {
    const pages = ['Kira', 'Aidat', 'Su'].map(name => new PdfPage()
        .table([72, 300, 500], [72, 92, 112], [['Kalem', 'Tutar'], [name, '1.000,00']])
        .text(72, 300, `${name} hakkında açıklama`)
        .table([72, 300, 500], [740, 760, 780], [[`${name} no`, '7'], ['Toplam', '5,00']]));
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.deepEqual([parsed.header, parsed.footer], [null, null]);
    const rows = parsed.elements.filter(element => element.type === 'table').flatMap(table => Array.from(table.rows, row =>
        Array.from(row.cells, cell => Array.from(cell.paragraphs, textOf).join('|')).join(' ')));
    for (const [text, count] of [['Kalem Tutar', 3], ['Toplam 5,00', 3], ['Kira 1.000,00', 1]]) {
        assert.equal(rows.filter(row => row === text).length, count, `${text}: ${rows}`);
    }
});

test('a page that ends early is followed by a page break, a full one is not', async () => {
    const short = new PdfPage();
    short.paragraph(80, LONG);
    const full = new PdfPage();
    for (let i = 0, y = 80; i < 38; i++, y += 18) full.text(72, y, `${i + 1}. satır burada biter.`);
    const last = new PdfPage();
    last.paragraph(80, `Son sayfa. ${LONG}`);
    const { parsed } = await convertPdf(buildPdf([short, full, last]));
    const kinds = parsed.elements.filter(element => element.type === 'pageBreak' || (element.type === 'paragraph' && textOf(element) !== ''));
    assert.equal(kinds[1].type, 'pageBreak', 'after the short page');
    assert.equal(kinds.filter(element => element.type === 'pageBreak').length, 1);
});

test('a paragraph that goes on over the page is one paragraph', async () => {
    const words = `${LONG} ${LONG} ${LONG}`.split(' ');
    const whole = new PdfPage();
    const end = whole.paragraph(0, words.join(' '));
    // Its lines, the last three moved to the next page
    const lines = whole.operators;
    const first = new PdfPage();
    const second = new PdfPage();
    const move = (line, y) => line.replace(/ [\d.]+ Tm/, ` ${(841.89 - y).toFixed(2)} Tm`);
    for (let i = 0; i < 35; i++) first.text(72, 72 + i * 18, `Satır ${i + 1}.`);
    const count = lines.length;
    lines.slice(0, 3).forEach((line, i) => first.operators.push(move(line, 72 + (35 + i) * 18)));
    lines.slice(3).forEach((line, i) => second.operators.push(move(line, 72 + i * 18)));
    assert.ok(end > 0 && count > 4);
    const { parsed } = await convertPdf(buildPdf([first, second]));
    assert.equal(textOf(parsed.elements[parsed.elements.length - 1]), words.join(' '));
});

test('Turkish letters a PDF names wrongly are put right, and reported', async () => {
    const page = new PdfPage();
    page.paragraph(80, `${LONG} DAĞITIM İŞLEMİ`);
    const { content, parsed, codes } = await convertPdf(buildPdf([page], { misread: true }));
    assert.ok(content.includes(`${LONG} DAĞITIM İŞLEMİ`), content);
    assert.ok(codes.includes('pdfTurkishLetters'));
    assert.ok(finding(parsed, 'pdfTurkishLetters').examples.includes('þ → ş'));
});

test('letters that belong to another language aren\'t taken for Turkish ones', async () => {
    const icelandic = await convertPdf(buildPdf([new PdfPage().text(72, 80, 'Þetta er bréf frá Sigurður Þórðarson, það var sent í gær.')], { misread: true }));
    assert.ok(icelandic.content.includes('Þetta er bréf frá Sigurður Þórðarson, það var sent í gær.'), icelandic.content);
    assert.ok(!icelandic.codes.includes('pdfTurkishLetters'));
    // A foreign name in a Turkish document whose own letters are named wrongly
    const mixed = await convertPdf(buildPdf([new PdfPage().text(72, 80, 'Davacı Þórður ile davalı şirket ve vekili')], { misread: true }));
    assert.ok(mixed.content.includes('Davacı Þórður ile davalı şirket ve vekili'), mixed.content);
});

test('outlined letters take the color of their outline, so none turn white on white', async () => {
    const page = new PdfPage();
    // Black outlines (RG) around white (rg)
    page.text(72, 80, 'Yalnız çizgi', { mode: 1, color: '0 0 0 RG 1 1 1' });
    page.text(72, 140, 'Çizgi ve dolgu', { mode: 2, color: '0 0 0 RG 1 1 1' });
    page.text(72, 200, 'Kırmızı dolgu', { mode: 0, color: '0 0 1 RG 1 0 0' });
    const { parsed } = await convertPdf(buildPdf([page]));
    const colors = ['Yalnız', 'Çizgi', 'Kırmızı'].map(start => find(parsed, start).runs[0].color || '#000000');
    assert.deepEqual(colors, ['#000000', '#000000', '#FF0000']);
});

test('white text on a dark area stays visible', async () => {
    const white = { color: '1 1 1' };
    const page = new PdfPage();
    page.fill(60, 60, 540, 120, '0 0 0.5').text(72, 95, 'Beyaz unvan', white);
    // A rounded shape and a gradient, which aren't kept
    page.operators.push(`0 0 0.5 rg 60 ${page.height - 200} m 540 ${page.height - 200} l 560 ${page.height - 180} 540 ${page.height - 160} 520 ${page.height - 160} c 60 ${page.height - 160} l h f`);
    page.text(72, 185, 'Yuvarlak alan', white);
    page.operators.push(`q 60 ${page.height - 280} 480 50 re W n /Sh sh Q`);
    page.text(72, 260, 'Renk geçişi', white);
    page.text(72, 330, 'Görünmeyen yazı', white);
    page.fill(72, 400, 272, 430, '0 0 0.5').table([72, 272, 472], [400, 430, 460], [['', 'Tutar'], ['Vekil', '100']]).text(77, 420, 'Taraf', white);
    const { parsed } = await convertPdf(buildPdf([page]));
    const look = start => { const { color, background } = find(parsed, start).runs[0]; return [color, background]; };
    assert.deepEqual(look('Beyaz'), ['#FFFFFF', '#000080']);
    assert.deepEqual(look('Yuvarlak'), [undefined, undefined]);
    assert.deepEqual(look('Renk'), [undefined, undefined]);
    assert.deepEqual(look('Görünmeyen'), ['#FFFFFF', undefined]);
    const cell = parsed.elements.find(element => element.type === 'table').rows[0].cells[0];
    assert.equal(cell.bgColor, '#000080');
    assert.deepEqual([cell.paragraphs[0].runs[0].color, cell.paragraphs[0].runs[0].background], ['#FFFFFF', undefined]);
});

test('a scanned page is written as a picture of the whole page, and reported', async () => {
    const scan = new PdfPage();
    scan.image(0, 0, 595.28, 841.89);
    // Text recognition's invisible words under the picture aren't what the page shows
    scan.paragraph(80, LONG, {}).toString();
    scan.operators = scan.operators.map(operator => operator.replace(' 0 Tr ', ' 3 Tr '));
    const text = new PdfPage();
    text.paragraph(80, LONG);
    const result = await convertPdf(buildPdf([scan, text]));
    assertOffsetsInBounds(result);
    assert.deepEqual(result.drawn.map(({ page, whole }) => [page, whole]), [[1, true]]);
    assert.deepEqual(finding(result.parsed, 'pdfScannedPages').occurrences.map(({ location }) => location), [{ kind: 'page', page: 1 }]);
    assert.equal(result.doc.querySelectorAll('elements image').length, 1);
    assert.equal(result.content.split(LONG).length - 1, 1, 'only the text page is text');
});

test('a picture is drawn from its place on the page, and one beside text is reported', async () => {
    const page = new PdfPage();
    page.text(72, 80, 'Kaşe ve imza:');
    page.image(72, 100, 172, 150);
    page.text(72, 200, 'Av. Ad Soyad');
    page.image(300, 190, 360, 220);
    const { parsed, drawn } = await convertPdf(buildPdf([page]));
    assert.deepEqual(drawn.map(({ whole, rulings }) => [whole, rulings]), [[false, false], [false, false]]);
    assert.deepEqual(drawn.map(({ box }) => [box.x0, box.y0, box.x1, box.y1].map(Math.round)), [[72, 100, 172, 150], [300, 190, 360, 220]]);
    const pictures = plain(parsed.elements).filter(element => element.runs && element.runs.some(run => run.type === 'image'));
    assert.deepEqual(pictures.map(element => [Math.round(element.runs[0].width), Math.round(element.runs[0].height)]), [[100, 50], [60, 30]]);
    assert.equal(finding(parsed, 'pdfPicturePlacement').count, 1);
});

test('a letterhead picture is written once; different pictures in one place, such as signatures, all stay', async () => {
    const make = (y0, y1) => buildPdf([1, 2, 3].map(number => {
        const page = new PdfPage().text(72, 300, `Sayfa metni ${number}`);
        page.image(100, y0, 200, y1);
        return page;
    }));
    const pictures = elements => plain(elements).flatMap(({ runs = [] }) => runs.filter(run => run.type === 'image').map(run => run.data));

    const same = (await convertPdf(make(40, 80))).parsed;
    assert.equal(pictures(same.header).length, 1);
    assert.equal(pictures(same.elements).length, 0);

    const signatures = ['AAAA', 'BBBB', 'CCCC'];
    const { parsed } = await convertPdf(make(740, 780), { drawAs: page => signatures[page - 1] });
    assert.deepEqual(pictures(parsed.elements), signatures);
    assert.deepEqual(pictures(parsed.footer || []), []);
});

test('Hebrew and Arabic are written in reading order, with the numbers and Latin words among them', async () => {
    // Drawn left to right as they look on the page, so each is typed here backwards
    const seen = text => Array.from(text).reverse().join('');
    const cases = [
        [seen('אבג'), 'אבג'],
        [`${seen('גדם')} ${seen('אבג')}`, 'אבג גדם'],
        [`${seen('גדם')} 1.250,00 ${seen('אבג')}`, 'אבג 1.250,00 גדם'],
        [`${seen('شركة')} ABC Ltd ${seen('אבג')} ${seen('אם')}`, 'אם אבג ABC Ltd شركة']
    ];
    // In a Turkish document, a name in Arabic or Hebrew leaves its sentence as it is
    const turkish = [
        [`Unvan: ${seen('شركة')} ${seen('אבג')} (2026)`, 'Unvan: אבג شركة (2026)'],
        ['Tutar 1.250,00 TL olarak hesaplanmıştır', 'Tutar 1.250,00 TL olarak hesaplanmıştır'],
        [seen('אבג'), 'אבג']
    ];
    for (const list of [cases, turkish]) {
        const page = new PdfPage();
        list.forEach(([drawn], i) => page.text(72, 80 + i * 60, drawn));
        const { parsed } = await convertPdf(buildPdf([page]));
        assert.deepEqual(texts(parsed.elements), list.map(([, expected]) => expected));
    }
});

test('columns are read one after the other', async () => {
    const page = new PdfPage();
    const column = (left, name) => {
        for (let i = 0; i < 12; i++) page.text(left, 100 + i * 18, `${name} sütun ${String(i + 1).padStart(2, '0')}. satırı dolu.`);
    };
    column(72, 'Sol');
    column(320, 'Sağ');
    const { parsed, content } = await convertPdf(buildPdf([page]));
    assert.ok(content.lastIndexOf('Sol sütun') < content.indexOf('Sağ sütun'), content);
    assert.equal(finding(parsed, 'pdfColumns').occurrences[0].location.page, 1);
});

test('list items keep their numbers and hang their text', async () => {
    const page = new PdfPage();
    const item = (y, number, text) => {
        page.text(90, y, number);
        return page.paragraph(y, text, { left: 108 });
    };
    let y = item(80, '1.', LONG);
    y = item(y, '2.', 'Kısa madde.');
    item(y, '3.', LONG);
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(texts(parsed.elements), [`1.→${LONG}`, '2.→Kısa madde.', `3.→${LONG}`]);
    const third = find(parsed, '3.');
    // From the margin, which is the list's own left edge on this page
    assert.ok(Math.abs(third.firstLineIndent + 18) <= 1, `hanging by ${third.firstLineIndent}`);
});

test('words split at the end of a line are joined and reported; a hyphen of their own stays', async () => {
    const page = new PdfPage();
    page.text(72, 80, 'Taraflar arasında düzenlenen hizmet sözleş-').text(72, 98, 'mesi 2024-2025 yıllarını kapsar.');
    const { content, parsed } = await convertPdf(buildPdf([page]));
    assert.match(content, /hizmet sözleşmesi 2024-2025 yıllarını kapsar\./);
    assert.deepEqual(finding(parsed, 'pdfHyphenation').examples, ['sözleş-mesi → sözleşmesi']);
});

test('what a UDF can\'t hold is reported: links, remarks, turned text, a signature, another paper size', async () => {
    const page = new PdfPage({ size: [612, 792] });
    page.paragraph(80, LONG);
    page.text(200, 600, 'TASLAK', { size: 60, angle: 45 });
    page.annotate('/Subtype /Link /Rect [72 700 200 720] /A << /S /URI /URI (https://example.org/karar) >>');
    page.annotate('/Subtype /Text /Rect [300 700 320 720] /Contents (Bu tarihi kontrol edin)');
    page.annotate('/Subtype /Widget /FT /Sig /T (Imza) /Rect [0 0 0 0] /V << /Type /Sig /Filter /Adobe.PPKLite /ByteRange [0 1 2 3] /Contents <00> >>');
    const { parsed, content } = await convertPdf(buildPdf([page]));
    assert.deepEqual(finding(parsed, 'pdfLinks').examples, ['https://example.org/karar']);
    assert.deepEqual(finding(parsed, 'pdfComments').examples, ['Bu tarihi kontrol edin']);
    assert.deepEqual(finding(parsed, 'pdfRotatedText').examples, ['TASLAK']);
    assert.ok(finding(parsed, 'pdfSignature'));
    assert.deepEqual(finding(parsed, 'pdfPageSetup').examples, ['216 × 279 mm']);
    assert.doesNotMatch(content, /TASLAK/);
});

test('a bar chart drawn as plain rectangles is kept as a picture', async () => {
    const page = new PdfPage();
    page.text(72, 80, 'Yıllara göre dağılım:');
    [30, 55, 80, 45].forEach((height, i) => page.fill(100 + i * 50, 300 - height, 140 + i * 50, 300, '0.2 0.4 0.7'));
    page.line(90, 300, 320, 300).line(90, 200, 90, 300);
    const { drawn } = await convertPdf(buildPdf([page]));
    assert.equal(drawn.length, 1);
    assert.equal(drawn[0].rulings, true, 'the bars themselves are drawn');
    assert.ok(drawn[0].box.x0 <= 90 && drawn[0].box.x1 >= 320 && drawn[0].box.y0 <= 200, 'with both axes');
});

test('a drawing keeps its own straight lines; a table border running through its place isn\'t drawn twice', async () => {
    const circle = (page, x, y) => page.operators.push(`${x} ${841.89 - y} m ${x} ${841.89 - y + 40} ${x + 60} ${841.89 - y + 40} ${x + 60} ${841.89 - y} c S`);
    const logo = new PdfPage();
    logo.text(72, 80, 'Metin');
    circle(logo, 100, 200);
    logo.line(110, 185, 150, 185);
    const seal = new PdfPage();
    seal.text(72, 80, 'Metin');
    circle(seal, 100, 200);
    seal.line(72, 185, 500, 185);
    const { drawn } = await convertPdf(buildPdf([logo, seal]));
    assert.deepEqual(drawn.map(({ page, rulings }) => [page, rulings]), [[1, true], [2, false]]);
});

test('a page turned by /Rotate is read the way it is shown', async () => {
    // Shown a quarter turn clockwise: up the paper is to the right of the screen
    const page = new PdfPage({ rotate: 90 });
    page.text(80, 770, 'Yan çevrilmiş sayfanın ilk satırı.', { angle: 90 });
    page.text(98, 770, 'İkinci satırı.', { angle: 90 });
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(texts(parsed.elements), ['Yan çevrilmiş sayfanın ilk satırı.', 'İkinci satırı.']);
    assert.equal(parsed.pageSetup.landscape, true);
});

test('a locked, a damaged and a file that isn\'t a PDF each fail with their own code', async () => {
    const page = new PdfPage();
    page.paragraph(80, LONG);
    await assert.rejects(convertPdf(buildPdf([page], { locked: true })), { code: 'pdfEncrypted' });
    await assert.rejects(convertPdf(Buffer.from('PDF değil')), { code: 'pdfCorrupt' });
    await assert.rejects(convertPdf(Buffer.alloc(0)), { code: 'pdfCorrupt' });
});

test('a PDF reader that can\'t be loaded has its own code, so the message isn\'t about the file', async () => {
    const { PdfParser } = loadConverter();
    const parser = new PdfParser({ loadLibrary: async () => { throw new Error('offline'); } });
    await assert.rejects(parser.parse(buildPdf([new PdfPage()])), { code: 'pdfLibrary' });
});

test('each page is announced before it is read, and cancelling stops at the next one', async () => {
    const pages = Array.from({ length: 4 }, (_, i) => new PdfPage().text(72, 80, `Sayfa metni ${i + 1}`));
    const pdf = buildPdf(pages);
    const seen = [];
    await convertPdf(pdf, { onPage: (page, count) => seen.push([page, count]) });
    assert.deepEqual(seen, [[1, 4], [2, 4], [3, 4], [4, 4]]);

    const read = [];
    const { parsed } = await convertPdf(pdf, { onPage: page => read.push(page), isCancelled: () => read.length >= 2 });
    assert.equal(parsed, null);
    assert.deepEqual(read, [1, 2]);
});

test('the file\'s own bytes are left alone, for the receipt\'s SHA-256', async () => {
    const pdf = buildPdf([new PdfPage().text(72, 80, 'Metin')]);
    const copy = Buffer.from(pdf);
    await convertPdf(pdf);
    assert.equal(pdf.length, copy.length);
    assert.ok(pdf.equals(copy));
});

test('pdf.js is opened without network access or WebAssembly', async () => {
    const library = await loadLibrary();
    const { PdfParser } = loadConverter();
    let options;
    const parser = new PdfParser({ loadLibrary: async () => ({ ...library, getDocument: given => { options = given; return library.getDocument(given); } }) });
    await parser.parse(buildPdf([new PdfPage().text(72, 80, 'Metin')]));
    assert.equal(options.useWasm, false);
    assert.equal(options.useWorkerFetch, false);
    assert.equal(options.url, undefined);
});

test('a narrow or moved table with tall rows keeps their empty space and is reported; a full one isn\'t', async () => {
    const convertTable = async (xs, ys) => {
        const page = new PdfPage();
        page.text(72, 80, 'Yukarıdaki metin');
        page.table(xs, ys, ys.slice(1).map((y, i) => [`a${i}`, `b${i}`]));
        return convertPdf(buildPdf([page]));
    };
    const moved = await convertTable([350, 410, 470], [100, 160, 220]);
    assert.deepEqual(finding(moved.parsed, 'pdfTables').occurrences, [{ example: 'a0', location: { kind: 'page', page: 1 } }]);
    const [first] = moved.doc.querySelectorAll('table row cell paragraph');
    assert.ok(Number(first.getAttribute('SpaceBelow')) > 30);
    assert.equal(moved.doc.querySelector('table').getAttribute('columnSpans'), '60,60');

    const full = await convertTable([72, 300, 523], [100, 118, 136]);
    assert.equal(finding(full.parsed, 'pdfTables'), null);
    assert.equal(full.doc.querySelector('table row cell paragraph').getAttribute('SpaceBelow'), null);
});
