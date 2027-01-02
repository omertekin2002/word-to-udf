const { test } = require('node:test');
const assert = require('node:assert/strict');
const { assertOffsetsInBounds } = require('./helpers');
const { PdfPage, buildPdf, convertPdf, widthOf } = require('./helpers/pdf');

// What a line drawn on a page is: the edge of a table's rows, an underline, a blank to fill in, a
// heading's rule or the bar beside a quotation. And the columns of tables with few lines.

const textOf = paragraph => (paragraph.runs || []).map(run => (run.type === 'tab' ? '→' : run.type === 'image' ? '[image]' : run.text)).join('');
const written = parsed => Array.from(parsed.elements).filter(element => element.type === 'paragraph' && textOf(element) !== '');
const texts = parsed => written(parsed).map(textOf);
const tablesOf = parsed => Array.from(parsed.elements).filter(({ type }) => type === 'table');
const cellsOf = table => Array.from(table.rows, row => Array.from(row.cells, cell => cell.paragraphs.map(textOf).join('|').trim()));

async function convert(...pages) {
    const result = await convertPdf(buildPdf(pages));
    assertOffsetsInBounds(result);
    return result.parsed;
}

const RIGHT = 523;
const BODY = 'Kiracı taşınmazı teslim aldığı tarihten beri aidatları ödememiş ve yapılan uyarılara karşın borcunu kapatmamıştır. ' +
    'Yönetim kurulu bu nedenle icra takibi başlatmış, borçlu ise takibe süresi içinde itiraz etmiştir. İtirazın iptali için bu dava açılmıştır.';

// ---- Columns ----------------------------------------------------------------------------------

test('years set to the left over values set to the right are columns of their own', async () => {
    const page = new PdfPage();
    const years = ['2016', '2017', '2018', '2019', '2020', '2021', '2022', '2023'];
    const rows = [['Temmuz', '5.152', '-', '5.539', '-', '-', '1.692', '60', '9.753'], ['Mart', '9.468', '9', '-', '51', '95', '85', '-', '96'],
        ['Haziran', '6.640', '3', '63', '-', '1.612', '-', '9.155', '52'], ['Ekim', '-', '75', '-', '4.671', '6.542', '2.689', '-', '88'], ['Ağustos', '3.466', '-', '7.511', '15', '2.481', '4.349', '2.751', '8.886']];
    page.line(85, 61.5, 538, 61.5, 1.5).line(85, 83.6, 538, 83.6, 0.7).line(85, 188.2, 538, 188.2, 1.5);
    const startOf = i => 178 + i * 45.4;
    page.text(87, 75.7, 'Dönem', { font: 'B', size: 8.5 });
    years.forEach((year, i) => page.text(startOf(i), 75.7, year, { font: 'B', size: 8.5 }));
    rows.forEach(([label, ...values], k) => {
        page.text(87, 96.7 + k * 21, label, { size: 8.5 });
        values.forEach((value, i) => page.right(startOf(i) + 40.5, 96.7 + k * 21, value, { size: 8.5 }));
    });
    const [table] = tablesOf(await convert(page));
    assert.deepEqual(cellsOf(table), [['Dönem', ...years], ...rows]);
});

test('a heading over two columns with their names under it keeps the columns apart', async () => {
    for (const hasLine of [false, true]) {
        const page = new PdfPage();
        page.line(72, 95, 523, 95, 1.5).line(72, 133, 523, 133, 0.7).line(72, 225, 523, 225, 1.5);
        page.text(120, 108, 'Ay', { font: 'B' }).text(255, 108, 'Kira Bedeli (TL)', { font: 'B' }).text(455, 108, 'Fark', { font: 'B' });
        page.text(221, 126, 'Ödenen', { font: 'B' }).text(329, 126, 'Ödenecek', { font: 'B' });
        if (hasLine) page.line(186, 113, 413, 113, 0.5);
        const rows = [['Aralık 2020', '12.912,69', '55,19', '19.616,54'], ['Ağustos 2021', '896,42', '33.850,40', '799,38'], ['Ekim 2022', '206,71', '1.062.833,23', '157,16'], ['Mayıs 2023', '489.152,99', '40.443,63', '356.925,93']];
        rows.forEach(([label, ...values], i) => {
            page.text(76, 148 + i * 20, label);
            values.forEach((value, k) => page.right([302, 412, 520][k], 148 + i * 20, value));
        });
        const [table] = tablesOf(await convert(page));
        const [first, second, ...others] = cellsOf(table);
        assert.deepEqual([first, second], [['Ay', 'Kira Bedeli (TL)', 'Fark'], ['', 'Ödenen', 'Ödenecek', '']]);
        assert.deepEqual(others, rows);
        const [heading] = Array.from(table.rows);
        assert.ok(!heading.cells[1].paragraphs[0].runs.some(run => run.underline));
    }
});

test('a table at the top of the right column takes no text of the left one', async () => {
    const page = new PdfPage();
    const left = `Banka şubesi yıllık bilançoyu her ayın ilk haftasında incelemiştir. ${BODY} ${BODY}`;
    page.text(72, 100, 'DAVA KONUSU OLAY', { font: 'B', size: 10 });
    page.paragraph(113, left, { left: 72, right: 295, size: 10, leading: 17, justify: true });
    const rows = [['Sorumlu', 'Kusur', 'Pay'], ['Sürücü', '%39', '7/14'], ['Arsa sahibi', '%95', '3/13']];
    rows.forEach((row, i) => row.forEach((text, k) => page.text([319, 430, 500][k], 100 + i * 10, text, { size: 8, font: i === 0 ? 'B' : 'T' })));
    for (const [i, y] of [102, 112, 122].entries()) page.line(317, y, 540, y, i === 0 ? 1.5 : 0.5);
    page.paragraph(150, `Olay günü mal sahibi araçtaki onarımı üstlenmiştir. ${BODY}`, { left: 317, right: 540, size: 10, leading: 17, justify: true });
    const parsed = await convert(page);
    const [table, ...others] = tablesOf(parsed);
    assert.equal(others.length, 0);
    assert.deepEqual(cellsOf(table), rows);
    assert.deepEqual(texts(parsed).slice(0, 2), ['DAVA KONUSU OLAY', left]);
});

test('the two lines of a heading in a table\'s cell are one paragraph', async () => {
    const page = new PdfPage();
    page.table([72, 200, 262, 520], [100, 142, 164, 186], [[], ['Kira', '1.200,00', 'Ocak ayı'], ['Aidat', '310,50', 'Şubat ayı']]);
    page.text(77, 125, 'Kalem', { font: 'B' }).text(205, 116, 'Ödenecek', { font: 'B' }).text(205, 135.5, 'Tutar', { font: 'B' }).text(267, 125, 'Açıklama', { font: 'B' });
    const [table] = tablesOf(await convert(page));
    assert.deepEqual(cellsOf(table)[0], ['Kalem', 'Ödenecek Tutar', 'Açıklama']);
});

// ---- Lines under text -------------------------------------------------------------------------

test('the top line of a table without others under its caption is neither a blank nor an underline', async () => {
    for (const isInside of [false, true]) {
        const page = new PdfPage();
        page.text(72, 100, 'Tablo 7. Husumet', { font: 'B' });
        page.line(isInside ? 126 : 72, 103, RIGHT, 103, 1.5);
        page.text(134, 123, 'Süre').text(190, 123, '2 hafta').text(330, 123, 'Duruşma').text(400, 123, '07.01.2023');
        page.text(134, 145, 'Celse').text(190, 145, '8').text(330, 145, 'Salon').text(400, 145, 'B-10');
        page.line(isInside ? 126 : 72, 156, RIGHT, 156, 1.5);
        const parsed = await convert(page);
        assert.equal(texts(parsed)[0], 'Tablo 7. Husumet');
        assert.ok(!written(parsed)[0].runs.some(run => run.underline));
    }
});

test('the underline of a line in one column isn\'t also written as a blank', async () => {
    const page = new PdfPage();
    const words = 'raporu ile bilirkişi raporu birlikte dik';
    // The right column's lines stand a little higher than those of the left one
    page.paragraph(84.6, `${BODY} ${BODY} ${BODY}`, { left: 50, right: 304, size: 11, leading: 13.5, justify: true });
    const y = page.paragraph(80, BODY, { left: 319, right: 573, size: 11, leading: 13.5, justify: true });
    page.text(319, y, words, { size: 11, wordSpacing: (254 - widthOf(words, 11)) / 5 }).line(319, y + 1.2, 573, y + 1.2, 0.7);
    page.paragraph(y + 13.5, `${BODY} ${BODY}`, { left: 319, right: 573, size: 11, leading: 13.5, justify: true });
    const parsed = await convert(page);
    assert.ok(!texts(parsed).some(text => text.includes('__')), texts(parsed).join('\n'));
    assert.ok(written(parsed).some(({ runs }) => runs.some(run => run.underline && run.text.includes('bilirkişi'))));
});

test('a form with a line under each of its headings keeps its blanks and is no table', async () => {
    const page = new PdfPage();
    const labels = ['Adı Soyadı', 'Telefon', 'E-posta'];
    ['A. KİMLİK BİLGİLERİ', 'B. BAŞVURU KONUSU', 'C. BEYAN'].forEach((heading, i) => {
        const y = 100 + i * 80;
        [[72, 'Evet'], [111, 'Hayır'], [155, 'Kısmen'], [214, 'Açıklama: ............................']].forEach(([x, text]) => page.text(x, y + 58, text, { size: 10 }));
        page.fill(72, y - 11, RIGHT, y + 4, '0.85 0.89 0.95');
        page.text(72, y, heading, { font: 'B' }).line(72, y + 4, RIGHT, y + 4, 1.5);
        labels.forEach((label, k) => page.text(72, y + 19 + k * 13, label, { size: 10 }).text(185, y + 19 + k * 13, ':', { size: 10 }).line(192, y + 20 + k * 13, 510, y + 20 + k * 13));
    });
    const parsed = await convert(page);
    assert.equal(tablesOf(parsed).length, 0);
    const found = texts(parsed);
    assert.equal(found.length, 15);
    assert.equal(found.filter(text => /^(?:Adı Soyadı|Telefon|E-posta)→: ?_{30,}$/.test(text)).length, 9);
});

// ---- Lines down beside text -------------------------------------------------------------------

test('the line down the left side of a quotation is written as its border', async () => {
    const page = new PdfPage();
    page.paragraph(80, BODY, { right: RIGHT, justify: true, leading: 14 });
    page.paragraph(160, BODY, { left: 90, right: 480, leading: 14 });
    page.line(84, 150, 84, 218, 1);
    page.paragraph(250, BODY, { right: RIGHT, justify: true, leading: 14 });
    const parsed = await convert(page);
    const [table, ...others] = tablesOf(parsed);
    assert.equal(others.length, 0);
    assert.deepEqual(cellsOf(table), [[BODY]]);
    assert.deepEqual(texts(parsed), [BODY, BODY]);
    assert.ok(!Array.from(parsed.findings).some(({ code }) => code === 'pdfDrawings'));
});

test('a line in the margin beside changed text is reported, one between columns isn\'t', async () => {
    const reported = async page => Array.from((await convert(page)).findings).some(({ code }) => code === 'pdfDrawings');
    const changed = new PdfPage();
    changed.paragraph(80, `${BODY} ${BODY}`, { right: RIGHT, justify: true, leading: 14 });
    changed.line(60, 95, 60, 125, 1);
    assert.equal(await reported(changed), true);
    const columns = new PdfPage();
    for (const left of [72, 310]) columns.paragraph(80, `${BODY} ${BODY}`, { left, right: left + 215, justify: true, leading: 14 });
    columns.line(298, 70, 298, 290);
    assert.equal(await reported(columns), false);
});

// ---- Margins ----------------------------------------------------------------------------------

test('a last page whose margins changed sides for binding has them of its own', async () => {
    const pages = [new PdfPage(), new PdfPage(), new PdfPage()];
    for (const page of pages.slice(0, 2)) page.paragraph(80, `${BODY} ${BODY} ${BODY}`, { left: 60, right: 476, justify: true, leading: 14 });
    const last = 'Kaydın bütünüyle geçersiz sayılması olasılığı düşüktür ancak talep edilen tutarın önemli ölçüde indirileceği değerlendirilmekte ve uzlaşma yolunun denenmesi önerilmektedir ayrıca.';
    pages[2].paragraph(80, last, { left: 120, right: 536, justify: true, leading: 14 });
    const parsed = await convert(...pages);
    const paragraph = written(parsed).at(-1);
    assert.equal(textOf(paragraph), last);
    assert.deepEqual([paragraph.leftIndent || 0, paragraph.rightIndent || 0], [0, 0]);
});

test('the lines around the names of a table\'s columns are no blank after the sentence over them', async () => {
    const page = new PdfPage();
    page.text(57, 700, 'Bunun üzerine, 3 Nisan 2012 günü taraflar tutanağı örneği ekte sunulan yazıyla');
    page.text(57, 716, 'askıya almıştır.');
    page.line(117, 725, 478, 725).line(117, 744, 478, 744);
    [['Taksit', 'Vade', 'Tutar'], ['1.', '03.01.2020', '40.204,17 TL'], ['2.', '18.02.2020', '808,66 TL']]
        .forEach((row, i) => row.forEach((text, k) => page.text([139, 240, 390][k], 738 + i * 18, text, { size: 10 })));
    const all = texts(await convert(page));
    assert.ok(all.some(text => text.endsWith('almıştır.')), all.slice(0, 3).join('|'));
});

test('the first line of a table under a list\'s last item is no blank after the item', async () => {
    const page = new PdfPage();
    page.paragraph(80, BODY);
    ['2 Ağustos 2011 günlü şartname,', 'Örnek bakım kartı'].forEach((text, i) => page.text(127.6, 664 + i * 23, '-', { size: 14 }).text(147, 664 + i * 23, text, { size: 14 }));
    page.line(139.9, 697.5, 469.5, 697.5).line(139.9, 756.8, 469.5, 756.8);
    [['Bedel', '6.060,17 TL'], ['İlgili Kişi', 'Örnek Kişi'], ['Teminat', '4.427,07 TL']].forEach(([label, value], i) => page.text(147, 712 + i * 19.6, label, { size: 13 }).text(255, 712 + i * 19.6, value, { size: 13 }));
    const parsed = await convert(page);
    assert.ok(texts(parsed).some(text => text.endsWith('Örnek bakım kartı')), texts(parsed).join('|'));
    // A blank after a mark still is one
    const form = new PdfPage();
    form.paragraph(80, BODY);
    form.text(72, 200, '1.').line(90, 202, 300, 202).text(72, 230, 'Son satır burada biter.');
    assert.ok(texts(await convert(form)).some(text => /^1\.[→\s]*_{5,}$/.test(text)));
});

test('the first line of a table close under its title further out is neither an underline nor a blank', async () => {
    const page = new PdfPage();
    page.paragraph(80, 'Tarafların sunduğu belgeler incelenmiş ve sözleşmenin feshine ilişkin ihtarnamenin süresinde gönderilmediği anlaşılmıştır.');
    page.text(72, 140, 'Çizelge 17: Yürürlük').line(122, 146, 424, 146).line(122, 284, 424, 284);
    [['Teminat', '8.612.022,40 TL'], ['Bedel', '3.948.929,64 TL'], ['Süre', '24 ay'], ['Ek Koşullar', ''], ['Kapsam', 'Örnek belge ve ekleri']]
        .forEach(([label, value], i) => { page.text(128, 160 + i * 24, label, { size: 10 }); if (value) page.text(219, 160 + i * 24, value, { size: 10 }); });
    page.paragraph(320, 'Deneme beyanı kabul edilmiştir.');
    const { parsed } = await convertPdf(buildPdf([page]));
    const title = Array.from(parsed.elements).find(({ runs }) => runs && Array.from(runs).some(({ text }) => text && text.includes('Çizelge')));
    assert.equal(Array.from(title.runs, ({ text }) => text).join(''), 'Çizelge 17: Yürürlük');
    assert.ok(Array.from(title.runs).every(({ underline }) => !underline));
});

test('a footnote no smaller than the text of a page of tables is one by its number after a word', async () => {
    const page = new PdfPage();
    const [size, raised] = [11, { size: 7 }];
    const rows = [['Duruşma Tarihi', '02/10/2012'], ['Taraf', 'Örnek Yazılım'], ['Süre', '2 hafta'], ['Harç', '640,39 TL']];
    for (const top of [80, 200, 320]) page.table([105, 290, 489], [0, 1, 2, 3, 4].map(i => top + i * 22), rows, { size });
    const text = 'Belgelerin bir örneği dosyada mevcuttur ve ektedir.';
    page.text(72, 600, text, { size: 11.5 }).text(72 + widthOf(text, 11.5), 596, '1', raised);
    page.line(72, 751, 185, 751).text(72, 766, '1', { size: 13 }).text(82, 766, 'Örnek tanık, tarihinde raporu gerekçe göstermeksizin istemiştir.', { size });
    // (The document's own text is larger, on its other page)
    const next = new PdfPage();
    next.paragraph(90, `${BODY} ${BODY} ${BODY} ${BODY}`, { size: 13 });
    const { parsed } = await convertPdf(buildPdf([page, next]));
    assert.ok(Array.from(parsed.findings, ({ code }) => code).includes('pdfFootnotes'));
});
