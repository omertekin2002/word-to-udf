const { test } = require('node:test');
const assert = require('node:assert/strict');
const { assertOffsetsInBounds } = require('./helpers');
const { PdfPage, buildPdf, convertPdf, widthOf } = require('./helpers/pdf');

// How a PDF's pages become one running text: headers, footers and page numbers, columns, page
// breaks, footnotes, and pages larger than the one written

const plain = value => JSON.parse(JSON.stringify(value));
/** A paragraph's text, tabs as → */
const textOf = paragraph => paragraph.runs.map(run => (run.type === 'tab' ? '→' : run.type === 'image' ? '[image]' : run.text)).join('');
/** The texts of the elements in order, tables as [cell | cell], empty lines left out */
const texts = elements => Array.from(elements, element => {
    if (element.type === 'pageBreak') return '<break>';
    if (element.type !== 'table') return textOf(element);
    return `[${Array.from(element.rows, row => Array.from(row.cells, cell => Array.from(cell.paragraphs, textOf).join(' / ')).join(' | ')).join(' | ')}]`;
}).filter(text => text !== '');
const finding = (parsed, code) => plain(parsed.findings.find(entry => entry.code === code) || null);
const examples = (parsed, code) => (finding(parsed, code) || { occurrences: [] }).occurrences.map(({ example, location }) => `${location.page || ''}:${example}`);

const WORDS = ('dava sözleşme taraf ödeme fesih ihtar belge tanık rapor karar kayıt teslim kusur zarar bedel süre talep cevap delil ortak ' +
    'şirket vekil madde hüküm kurul genel').split(' ');
let seed = 0;
/** A sentence of `count` words, another one each time, that names itself */
const prose = (name, count = 60) => [name, ...Array.from({ length: count - 2 }, (_, i) => WORDS[(seed = (seed * 7 + i + 3) % 1009) % WORDS.length]), 'sonu.'].join(' ');

/** Pages full of running text, one paragraph over all of them, each with what `extra` draws on it */
function runningPages(count, extra, { top = 90, bottom = 760, length = 1500 } = {}) {
    const words = prose('Başlangıç', length).split(' ');
    return Array.from({ length: count }, (_, i) => {
        const page = new PdfPage();
        extra(page, i);
        for (let y = top; y <= bottom && words.length > 0; y += 16) {
            const line = [];
            while (words.length > 0 && widthOf([...line, words[0]].join(' '), 12) <= 451) line.push(words.shift());
            page.text(72, y, line.join(' '), { wordSpacing: line.length > 1 && words.length > 0 ? (451 - widthOf(line.join(' '), 12)) / (line.length - 1) : 0 });
        }
        return page;
    });
}

test('titles, numbers of cases and dates that go up with the pages stay on their pages', async () => {
    const cases = [
        [i => `EK-${i + 1}`, 'B'], [i => `EK ${i + 1}`, 'T'], [i => `TANIK ${i + 1}`, 'T'], [i => `MADDE ${i + 5} -`, 'T'], [i => `${i + 1}.`, 'B'],
        [i => `Fatura No: 2024/${i + 1}`, 'B'], [i => `Senet No: ${i + 1}`, 'B'], [i => `Celse Tarihi: 1${i + 1}.05.2024`, 'T'], [i => `${2021 + i}`, 'T']
    ];
    for (const [title, font] of cases) {
        const pages = [0, 1, 2].map(i => {
            const page = new PdfPage().centered(60, title(i), { font });
            page.paragraph(110, prose(`Metin${i}`));
            return page;
        });
        const { parsed } = await convertPdf(buildPdf(pages));
        const written = texts(parsed.elements);
        for (const i of [0, 1, 2]) assert.ok(written.includes(title(i)), `${title(i)}: ${written}`);
        assert.equal(parsed.header, null);
        assert.equal(finding(parsed, 'pdfPageNumbers'), null);
    }
    const codes = [0, 1, 2].map(i => {
        const page = new PdfPage().text(72, 800, `Doğrulama kodu: ABC-10${i + 1}`, { size: 9 });
        page.paragraph(80, prose(`Metin${i}`));
        return page;
    });
    const { content } = await convertPdf(buildPdf(codes));
    for (const i of [1, 2, 3]) assert.ok(content.includes(`ABC-10${i}`));
});

test('page numbers in their usual forms go, with nothing left of them', async () => {
    const forms = [n => `Sayfa ${n} / Toplam 3`, n => `${n}. Sayfa`, n => `${n}/3 Sayfa`, n => `Sf. ${n}`, n => `~ ${n} ~`, n => `- ${n} -`, n => ['i', 'ii', 'iii'][n - 1]];
    for (const form of forms) {
        const { parsed } = await convertPdf(buildPdf(runningPages(3, (page, i) => page.centered(805, form(i + 1), { size: 10 }))));
        assert.equal(parsed.footer, null, form(1));
        // Written as the UDF's own, but for Roman ones, which it doesn't have
        const isRoman = form(1) === 'i';
        assert.equal(Boolean(parsed.pageNumber), !isRoman, form(1));
        assert.deepEqual(examples(parsed, 'pdfPageNumberWritten'), isRoman ? [] : [`1:${form(1)}`]);
        assert.deepEqual(examples(parsed, 'pdfPageNumbers'), isRoman ? ['1:i', '2:ii', '3:iii'] : []);
        assert.equal(texts(parsed.elements).length, 1, `${form(1)}: the paragraph goes on over the pages`);
    }
});

test('a footer or header of several lines goes there whole, the page number beside one of them or not', async () => {
    const footer = await convertPdf(buildPdf(runningPages(3, (page, i) => page
        .centered(796, 'Örnek Hukuk Bürosu - Örnek Mah. No: 1', { size: 8 }).centered(807, 'Tel: 000 000 00 00', { size: 8 }).right(523, 807, String(i + 1), { size: 8 }))));
    assert.deepEqual(texts(footer.parsed.footer), ['Örnek Hukuk Bürosu - Örnek Mah. No: 1', 'Tel: 000 000 00 00']);
    assert.equal(texts(footer.parsed.elements).length, 1);
    assert.equal(footer.parsed.pageNumber.fontSize, 8);

    const lines = ['T.C.', 'ÖRNEK BAKANLIĞI', 'Örnek Genel Müdürlüğü', 'Hukuk Dairesi', 'Örnek Şubesi', 'Örnek Mah. No: 1', 'Tel: 000', 'ornek@ornek.example'];
    const tall = await convertPdf(buildPdf(runningPages(2, page => lines.forEach((line, i) => page.centered(30 + i * 11, line, { size: 9 })), { top: 140 })));
    assert.deepEqual(texts(tall.parsed.header), lines);
    assert.equal(texts(tall.parsed.elements).length, 1);
});

test('a table that heads or ends every page is written once, as lines with tabs', async () => {
    const { parsed, content } = await convertPdf(buildPdf(runningPages(3, (page, i) => page
        .table([72, 230, 400, 523], [30, 50, 70], [['ÖRNEK A.Ş.', 'GİZLİLİK FORMU', 'ÖR.001'], ['Yayın 2024', 'Rev 2', `Sayfa ${i + 1}/3`]], { size: 9 }))));
    assert.deepEqual(texts(parsed.header), ['ÖRNEK A.Ş.→GİZLİLİK FORMU→ÖR.001', 'Yayın 2024→Rev 2']);
    assert.ok(!parsed.elements.some(element => element.type === 'table'));
    assert.equal(texts(parsed.elements).length, 1);
    assert.ok(parsed.pageNumber);
    assert.equal(content.split('ÖRNEK A.Ş.').length, 2);
});

test('headers of odd and even pages are both written, and the pages without them listed', async () => {
    const { parsed } = await convertPdf(buildPdf(runningPages(4, (page, i) => (i % 2 === 0
        ? page.text(72, 45, 'Yazar Ad Soyad', { size: 9 }) : page.right(523, 45, 'Örnek Kitap', { size: 9 })))));
    assert.deepEqual(texts(parsed.header), ['Yazar Ad Soyad→Örnek Kitap']);
    assert.equal(texts(parsed.elements).length, 1);
    assert.deepEqual(examples(parsed, 'pdfVaryingHeaders').sort(), ['1:Örnek Kitap', '2:Yazar Ad Soyad', '3:Örnek Kitap', '4:Yazar Ad Soyad']);

    const later = await convertPdf(buildPdf(runningPages(2, (page, i) => i > 0 && page.text(72, 45, `Dosya: Örnek davası Sayfa ${i + 1}`, { size: 9 }))));
    assert.deepEqual(texts(later.parsed.header), ['Dosya: Örnek davası']);
    assert.deepEqual(examples(later.parsed, 'pdfVaryingHeaders'), ['1:Dosya: Örnek davası']);
});

test('a header with the page number that the first page lacks is one, however close the text is under it', async () => {
    const { parsed } = await convertPdf(buildPdf(runningPages(3, (page, i) => {
        if (i > 0) page.text(72, 57, 'Genel Hükümler', { size: 10 }).right(523, 57, `Sayfa ${i + 1}`, { size: 10 }).centered(68.7, 'Örnek Mahallesi, Deneme Sokak No: 1', { size: 10 });
    }, { top: 82, bottom: 480, length: 3000 })));
    assert.deepEqual(texts(parsed.elements).filter(text => /Sayfa|Mahallesi/.test(text)), []);
    assert.deepEqual(texts(parsed.header), ['Genel Hükümler', 'Örnek Mahallesi, Deneme Sokak No: 1']);
});

test('two lines repeated at the very top of both pages are the header, with the text right under them', async () => {
    const pages = [0, 1].map(i => {
        const page = new PdfPage().text(50, 35.3, 'Ref: 534-92', { size: 11 }).right(545, 35.3, 'Örnek Enerji A.Ş.', { size: 11 }).centered(47.9, 'Örnek Mahallesi, Deneme Sokak No: 1', { size: 11 });
        for (let k = 0; k < 28; k++) page.text(50, 60 + k * 24.5, `Madde ${i * 28 + k + 1} hakkında örnek belgeler incelenmiş ve taraflara bildirilmiştir.`, { size: 10 });
        return page;
    });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.deepEqual(texts(parsed.elements).filter(text => /Ref|Mahallesi/.test(text)), []);
    assert.deepEqual(texts(parsed.header), ['Ref: 534-92→Örnek Enerji A.Ş.', 'Örnek Mahallesi, Deneme Sokak No: 1']);
});

test('a heading of each annex stays in the text where the cover\'s text begins as close to the top', async () => {
    const pages = [0, 1, 2, 3].map(i => {
        const page = new PdfPage().text(85, 28, 'T.C. ÖRNEK İLÇESİ', { size: 9 });
        page.text(i === 0 ? 215 : 85, 40.5, i === 0 ? 'KAPAK SAYFASI' : 'EK LİSTESİ', { size: 11, font: 'B' });
        for (let k = 0; k < 5 + i * 3; k++) page.text(120, 57 + k * 16.7, `Madde ${i * 20 + k + 1} hakkında belgeler incelenmiş ve bildirilmiştir.`, { size: 11 });
        return page;
    });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.equal(texts(parsed.elements).filter(text => text === 'EK LİSTESİ').length, 3);
    assert.deepEqual(texts(parsed.header), ['T.C. ÖRNEK İLÇESİ']);
});

test('two lines at the very top of all pages but the first are the header, with the text right under them', async () => {
    const pages = [0, 1, 2].map(i => {
        const page = new PdfPage();
        if (i > 0) page.text(85, 37.9, 'Av. Örnek Kişi', { size: 11 }).right(539, 37.9, 'Örnek Bürosu', { size: 11 }).centered(50.5, 'Örnek Birimi', { size: 11 });
        for (let k = 0; k < 28; k++) page.text(85, 69.6 + k * 24.5, `Madde ${i * 28 + k + 1} hakkında belgeler incelenmiş ve bildirilmiştir.`, { size: 13 });
        return page;
    });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.deepEqual(texts(parsed.elements).filter(text => /Birimi|Bürosu/.test(text)), []);
    assert.deepEqual(texts(parsed.header), ['Av. Örnek Kişi→Örnek Bürosu', 'Örnek Birimi']);
});

test('the changing names of chapters in the margin don\'t cut the text that runs over the page', async () => {
    const names = ['Giriş', 'Olaylar', 'Sonuç'];
    const { parsed } = await convertPdf(buildPdf(runningPages(3, (page, i) => page.text(72, 45, names[i], { size: 9 }).right(523, 45, String(i + 1), { size: 9 }))));
    const written = texts(parsed.elements);
    assert.deepEqual(written.filter(text => names.includes(text)), names);
    assert.equal(written.length, 4);
    assert.ok(parsed.pageNumber);
});

test('a heading and a signature that only some of the pages have stay on those', async () => {
    const pages = ['ÖRNEK MAHKEMESİNE', 'ÖRNEK MAHKEMESİNE', 'VEKALETNAME'].map((title, i) => {
        const page = new PdfPage().centered(60, title);
        page.paragraph(110, prose(`Metin${i}`));
        if (i < 2) page.right(523, 740, 'Davacı Vekili');
        return page;
    });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.deepEqual([parsed.header, parsed.footer], [null, null]);
    const written = texts(parsed.elements);
    assert.equal(written.filter(text => text === 'ÖRNEK MAHKEMESİNE').length, 2);
    assert.equal(written.filter(text => text === 'Davacı Vekili').length, 2);
    assert.ok(written.includes('VEKALETNAME'));
});

test('a header paragraph of several lines is one paragraph', async () => {
    const text = prose('Üstbilgi', 30);
    const { parsed } = await convertPdf(buildPdf(runningPages(2, page => page.paragraph(30, text, { size: 9, leading: 11, justify: true }))));
    assert.equal(parsed.header.length, 1);
    assert.match(textOf(parsed.header[0]), /^Üstbilgi .* sonu\.$/);
    assert.equal(parsed.header[0].alignment, 'justify');
});

const LEFT = { left: 72, right: 285, size: 10, leading: 13 };
const RIGHT = { left: 310, right: 523, size: 10, leading: 13 };

test('short texts side by side are read one after the other', async () => {
    const [a, b, c] = ['A', 'B', 'C'].map(name => prose(name, 17));
    const page = new PdfPage();
    page.paragraph(80, prose('Üst', 40));
    page.paragraph(200, a, LEFT);
    page.paragraph(200, b, RIGHT);
    page.paragraph(300, prose('Alt', 40));
    const { parsed } = await convertPdf(buildPdf([page]));
    const written = texts(parsed.elements);
    assert.deepEqual(written.slice(1, 3), [a, b]);
    assert.equal(finding(parsed, 'pdfColumns').count, 1);

    const three = new PdfPage();
    three.paragraph(80, prose('Üst', 40));
    [a, b, c].forEach((text, i) => three.paragraph(200, text, { left: 72 + i * 155, right: 213 + i * 155, size: 9, leading: 12 }));
    assert.deepEqual(texts((await convertPdf(buildPdf([three]))).parsed.elements).slice(1), [a, b, c]);
});

test('labels with their values, and signatures side by side, stay lines', async () => {
    const page = new PdfPage();
    [['DAVACI', ': Ad Soyad, Örnek Mahallesi No: 1'], ['VEKİLİ', ': Av. Ad Soyad, Örnek Caddesi No: 2'], ['DAVALI', ': Örnek Ltd. Şti., Deneme Sokak No: 3'],
        ['KONU', ': Alacak talebimiz hakkında dilekçedir']].forEach(([label, value], i) => page.text(72, 80 + i * 16, label).text(200, 80 + i * 16, value));
    page.text(72, 300, 'Kiraya Veren Ad Soyad').text(330, 300, 'Kiracı Olan Ad Soyad').text(72, 316, 'Örnek Mah. No: 1').text(330, 316, 'Deneme Mah. No: 2')
        .text(72, 332, '(imza)').text(330, 332, '(imza)');
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(texts(parsed.elements), ['DAVACI→: Ad Soyad, Örnek Mahallesi No: 1', 'VEKİLİ→: Av. Ad Soyad, Örnek Caddesi No: 2',
        'DAVALI→: Örnek Ltd. Şti., Deneme Sokak No: 3', 'KONU→: Alacak talebimiz hakkında dilekçedir', 'Kiraya Veren Ad Soyad→Kiracı Olan Ad Soyad',
        'Örnek Mah. No: 1→Deneme Mah. No: 2', '(imza)→(imza)']);
    assert.equal(finding(parsed, 'pdfColumns'), null);
});

test('a last page with only a left column stays a running text', async () => {
    const both = new PdfPage();
    both.paragraph(80, prose('A', 330), LEFT);
    both.paragraph(80, prose('B', 330), RIGHT);
    const last = new PdfPage();
    last.paragraph(80, prose('C', 60), LEFT);
    const { parsed } = await convertPdf(buildPdf([both, last]));
    const written = texts(parsed.elements).filter(text => text !== '<break>');
    assert.deepEqual(written.map(text => text[0]), ['A', 'B', 'C']);

    const short = new PdfPage();
    short.paragraph(80, prose('C', 60), LEFT);
    short.paragraph(80, prose('D', 8), RIGHT);
    const two = texts((await convertPdf(buildPdf([both, short]))).parsed.elements).filter(text => text !== '<break>');
    assert.deepEqual(two.map(text => text[0]), ['A', 'B', 'C', 'D']);
});

test('tables and pictures stay in their column', async () => {
    const page = new PdfPage();
    page.paragraph(80, prose('A1', 50), LEFT);
    page.table([72, 180, 285], [200, 216, 232], [['Kira', '1.000'], ['Aidat', '5']], { size: 9 });
    page.paragraph(250, prose('A2', 50), LEFT);
    page.paragraph(80, prose('B1', 50), RIGHT);
    page.image(340, 210, 480, 300);
    page.paragraph(320, prose('B2', 50), RIGHT);
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(texts(parsed.elements).map(text => text.slice(0, 2)), ['A1', '[K', 'A2', 'B1', '[i', 'B2']);
    assert.equal(finding(parsed, 'pdfPicturePlacement'), null);
});

test('a paragraph that goes on at the top of the next column is one', async () => {
    const page = new PdfPage();
    const words = prose('Uzun', 160).split(' ');
    for (const { left } of [LEFT, RIGHT]) {
        for (let y = 80; y < 80 + 13 * 14 && words.length > 0; y += 13) {
            const line = [];
            while (words.length > 0 && widthOf([...line, words[0]].join(' '), 10) <= 213) line.push(words.shift());
            page.text(left, y, line.join(' '), { size: 10 });
        }
    }
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.equal(words.length, 0);
    assert.equal(texts(parsed.elements).length, 1);
});

test('the heading of a column doesn\'t join the last words of the one before', async () => {
    const page = new PdfPage();
    const claim = 'Davacı sözleşmenin feshini istemiş ve noterden bildirimde bulunmuştur';
    const answer = 'Fesih haksız olup sözleşmenin ilgili maddesine açıkça aykırıdır efendim';
    [['İddia', claim], ['Cevap', answer]].forEach(([title, text], i) => {
        const column = { left: 72 + i * 228, right: 270 + i * 253, size: 11, leading: 14 };
        page.text(column.left, 80, title, { size: 11 });
        for (let row = 0; row < 3; row++) page.paragraph(100 + row * 34, `${text} ${title}`, column);
    });
    const { parsed } = await convertPdf(buildPdf([page]));
    const written = texts(parsed.elements);
    assert.ok(written.includes('Cevap'), String(written));
});

test('columns with lines a little apart keep their own baselines and sizes', async () => {
    const page = new PdfPage();
    page.paragraph(80, prose('A', 90), { ...LEFT, size: 11, leading: 13.5 });
    page.paragraph(80, prose('B', 90), { ...RIGHT, size: 9, leading: 11 });
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(texts(parsed.elements).map(text => text[0]), ['A', 'B']);
    assert.deepEqual(plain(parsed.elements.filter(element => element.runs).map(({ runs }) => runs[0].fontSize)), [11, 9]);
});

test('columns inside a frame are read one after the other', async () => {
    const page = new PdfPage().table([60, 535], [60, 400], [['']]);
    const [a, b] = ['A', 'B'].map(name => prose(name, 70));
    page.paragraph(85, a, LEFT);
    page.paragraph(85, b, RIGHT);
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(texts(parsed.elements), [`[${a} / ${b}]`]);
    assert.equal(finding(parsed, 'pdfColumns').count, 1);
});

test('a heading that would have fitted, and what follows an empty page, start a new page', async () => {
    const full = to => {
        const page = new PdfPage();
        for (let y = 80; y < to; y += 14) page.text(72, y, 'dava sözleşme taraf ödeme fesih ihtar belge tanık rapor karar kayıt teslim kusur zarar');
        return page.text(72, to, 'Son kısa satır.');
    };
    const chapter = new PdfPage().text(72, 80, 'EK-1 TANIK BEYANLARI', { font: 'B' });
    chapter.paragraph(110, prose('Beyan', 700), { leading: 14 });
    const heading = await convertPdf(buildPdf([full(690), chapter]));
    assert.ok(texts(heading.parsed.elements).join('|').includes('Son kısa satır.|<break>|EK-1'));

    const plainPage = new PdfPage();
    plainPage.paragraph(80, prose('Devam', 60), { leading: 14 });
    const blank = await convertPdf(buildPdf([full(760), new PdfPage(), plainPage]));
    assert.ok(texts(blank.parsed.elements).join('|').includes('Son kısa satır.|<break>|<break>|Devam'));
    assert.equal(finding(blank.parsed, 'pdfBlankPages'), null);
    const ends = await convertPdf(buildPdf([new PdfPage(), plainPage, new PdfPage()]));
    assert.deepEqual(finding(ends.parsed, 'pdfBlankPages').occurrences.map(({ location }) => location.page), [1, 3]);
});

test('each slide starts a page, however full the one before', async () => {
    const slides = [1, 2, 3].map(n => {
        const page = new PdfPage({ size: [960, 540] }).text(48, 70, `Slayt ${n}`, { size: 36 });
        for (let i = 0; i < 9; i++) page.text(48, 130 + i * 42, `Madde ${n}${i} dava sözleşme taraf ödeme`, { size: 24 });
        return page;
    });
    const { parsed } = await convertPdf(buildPdf(slides));
    assert.deepEqual(texts(parsed.elements).filter(text => /^(?:<|Slayt)/.test(text)), ['Slayt 1', '<break>', 'Slayt 2', '<break>', 'Slayt 3']);
});

test('a signature under a line stays in its place, and footnotes with a mark go to the end', async () => {
    const signed = new PdfPage();
    signed.paragraph(80, prose('Metin', 60));
    signed.line(72, 700, 200, 700).text(72, 714, 'Kiracı (imza)', { size: 10 }).text(72, 728, 'Ad Soyad', { size: 10 });
    const next = new PdfPage();
    next.paragraph(80, prose('Ekler', 60));
    const signature = await convertPdf(buildPdf([signed, next]));
    const written = texts(signature.parsed.elements);
    assert.ok(written.indexOf('Ad Soyad') < written.findIndex(text => text.startsWith('Ekler')));
    assert.equal(finding(signature.parsed, 'pdfFootnotes'), null);

    const noted = new PdfPage().text(72, 80, 'Bu konuda bir karar vardır').text(72 + widthOf('Bu konuda bir karar vardır', 12), 75, '1', { size: 7 });
    noted.paragraph(110, prose('Metin', 60));
    noted.line(72, 700, 200, 700).text(72, 711, '1', { size: 6 }).text(76, 714, 'Dipnotun metni', { size: 10 });
    const notes = await convertPdf(buildPdf([noted, next]));
    assert.match(texts(notes.parsed.elements).at(-1), /1 ?Dipnotun metni$/);
    assert.equal(finding(notes.parsed, 'pdfFootnotes').count, 1);
});

test('a footnote that goes on under a line across the next page follows its beginning', async () => {
    const pages = runningPages(2, (page, i) => {
        if (i === 0) {
            page.line(72, 700, 216, 700);
            page.text(72, 714, '1 dava sözleşme taraf ödeme fesih ihtar belge tanık rapor karar kayıt teslim kusur zarar bedel süre belge', { size: 10 });
        } else {
            page.line(72, 700, 523, 700);
            page.text(72, 714, 'dipnotun kalan metni burada biter.', { size: 10 });
        }
    }, { bottom: 680 });
    const { parsed } = await convertPdf(buildPdf(pages));
    const written = texts(parsed.elements);
    assert.match(written.at(-1), /^1 dava .* süre belge dipnotun kalan metni burada biter\.$/);
    assert.equal(written.filter(text => text.includes('kalan metni')).length, 1);
});

test('the numbered rows of a table in small type under a line at the page\'s end aren\'t footnotes', async () => {
    const small = { size: 9 };
    // The line under the heads is drawn cell by cell, or is one and as short as a footnotes' line
    for (const [xs, isWhole] of [[[72, 126, 252, 388, 523], false], [[72, 126, 200, 300], true]]) {
        const page = new PdfPage();
        page.paragraph(80, prose('Metin', 60));
        const cells = (y, texts) => xs.slice(0, -1).forEach((x, i) => page.text(x + 4, y, texts[i], small));
        cells(600, ['No', 'Vade', 'Tutar', 'Bakiye']);
        if (isWhole) page.line(xs[0], 604, xs[xs.length - 1], 604);
        else xs.slice(1).forEach((x, i) => page.line(xs[i], 604, x, 604));
        for (let i = 1; i <= 6; i++) cells(600 + i * 16, [`${i}`, `1${i}.05.2024`, `${i}00,50`, `${i}.000`]);
        const next = new PdfPage();
        next.paragraph(80, prose('Sonraki', 60));
        const { parsed, content } = await convertPdf(buildPdf([page, next]));
        assert.equal(finding(parsed, 'pdfFootnotes'), null);
        assert.ok(content.indexOf('16.05.2024') < content.indexOf('Sonraki'), content);
        if (!isWhole) {
            const { rows } = Array.from(parsed.elements).find(({ type }) => type === 'table');
            assert.deepEqual(Array.from(rows[1].cells, ({ paragraphs }) => texts(paragraphs).join('|')), ['1', '11.05.2024', '100,50', '1.000']);
        }
    }
});

test('a justified footnote stays one where long addresses left few words on its lines', async () => {
    const page = new PdfPage();
    page.paragraph(80, prose('Metin', 60));
    page.line(72, 700, 216, 700).text(72, 713, '1', { size: 6 });
    const spread = (x, y, words) => {
        const gap = (523 - x - words.reduce((width, word) => width + widthOf(word, 9), 0)) / (words.length - 1);
        for (const word of words) {
            page.text(x, y, word, { size: 9 });
            x += widthOf(word, 9) + gap;
        }
    };
    spread(78, 716, ['Karar', 'metni', 'için', 'bakınız:']);
    spread(72, 728, ['Diğer', 'karar', 'ise', 'budur:']);
    page.text(72, 740, `http://ornek.invalid/${'b'.repeat(70)}.`, { size: 9 });
    const next = new PdfPage();
    next.paragraph(80, prose('Sonraki', 60));
    const { parsed, content } = await convertPdf(buildPdf([page, next]));
    assert.ok(finding(parsed, 'pdfFootnotes'));
    assert.ok(content.indexOf('Sonraki') < content.indexOf('bakınız'));
});

test('the notes under two columns aren\'t the rows of a table under the columns\' last line', async () => {
    const page = new PdfPage();
    for (const [i, left] of [72, 310].entries()) {
        // Both end level, right above their notes
        const words = prose(i ? 'Sağ' : 'Sol', 400).split(' ');
        for (let y = 80; y <= 690; y += 14) {
            let line = words.shift();
            while (widthOf(`${line} ${words[0]}`, 12) <= 213) line += ` ${words.shift()}`;
            page.text(left, y, line);
        }
        // The second column has one note, level with the last of the first one's
        page.line(left, 696 + i * 14, left + 100, 696 + i * 14);
        for (let k = i; k < 2; k++) page.text(left, 708.5 + k * 14, `${i + k + 1}`, { size: 6 }).text(left + 4, 710 + k * 14, `Bkz. örnek eser, s. ${i + k + 14}.`, { size: 9 });
    }
    const next = new PdfPage();
    next.paragraph(80, prose('Sonraki', 60));
    const { parsed, content } = await convertPdf(buildPdf([page, next]));
    assert.ok(finding(parsed, 'pdfFootnotes'), content);
    assert.ok(content.indexOf('Sonraki') < content.indexOf('Bkz.'), content);
});

test('tab stops of a landscape page are scaled to the width of the page written', async () => {
    const pages = runningPages(3, () => {});
    const wide = new PdfPage({ size: [841.89, 595.28] });
    for (let i = 0; i < 4; i++) wide.text(72, 80 + i * 20, `Ad ${i}`).text(300, 80 + i * 20, `Görev ${i}`).text(520, 80 + i * 20, `Tarih ${i}`).right(770, 80 + i * 20, `Tutar ${i}`);
    const result = await convertPdf(buildPdf([...pages, wide]));
    assertOffsetsInBounds(result);
    const rows = result.parsed.elements.filter(element => element.tabStops);
    assert.deepEqual(Array.from(rows, textOf), [0, 1, 2, 3].map(i => `Ad ${i}→Görev ${i}→Tarih ${i}→Tutar ${i}`));
    const { leftMargin, rightMargin } = result.parsed.pageSetup;
    for (const row of rows) for (const { position } of row.tabStops) assert.ok(position <= 595.28 - leftMargin - rightMargin + 1, String(position));
});

test('the signature under a short text stays below it, however alike the pages end', async () => {
    const pages = [0, 1, 2].map(i => {
        const page = new PdfPage().centered(80, `ÖRNEK ${i + 1}. MAHKEMESİNE`);
        page.paragraph(120, prose(`Talep${i}`, 60));
        return page.right(523, 340, 'Av. Ad Soyad');
    });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.equal(parsed.footer, null);
    assert.equal(texts(parsed.elements).filter(text => text === 'Av. Ad Soyad').length, 3);
});

test('a table of signatures to be filled in on every page stays a table', async () => {
    const pages = [0, 1, 2].map(i => {
        const page = new PdfPage().table([72, 300, 523], [740, 760, 800], [['KİRAYA VEREN', 'KİRACI'], ['', '']], { size: 10 });
        page.paragraph(80, prose(`Metin${i}`, 300));
        return page;
    });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.equal(parsed.footer, null);
    assert.equal(parsed.elements.filter(element => element.type === 'table').length, 3);
});

test('a number beside its label counts the thing it names, not the pages', async () => {
    const drawn = [
        [(page, n) => page.table([72, 300, 523], [40, 60, 80], [['Form Adı', 'Teslim Tutanağı'], ['Sıra', String(n)]]), n => `[Form Adı | Teslim Tutanağı | Sıra | ${n}]`],
        [(page, n) => page.text(72, 770, 'Toplam adet').right(523, 770, String(n)), n => `Toplam adet→${n}`],
        [(page, n) => page.text(72, 770, `${n}.`).text(100, 770, 'Taraflar anlaşmıştır'), n => `${n}.→Taraflar anlaşmıştır`],
        [(page, n) => page.text(72, 40, 'EK', { size: 10 }).right(523, 40, String(n), { size: 10 }), n => `EK→${n}`],
        [(page, n) => page.text(72, 60, `Sayfa ${n} de yazan hüküm geçerlidir`), n => `Sayfa ${n} de yazan hüküm geçerlidir`]
    ];
    for (const [draw, written] of drawn) {
        const pages = [1, 2, 3].map(n => {
            const page = new PdfPage();
            draw(page, n);
            page.paragraph(110, prose(`Metin${n}`, 250));
            return page;
        });
        const { parsed } = await convertPdf(buildPdf(pages));
        const all = texts(parsed.elements);
        for (const n of [1, 2, 3]) assert.ok(all.includes(written(n)), `${written(n)}: ${all.map(text => text.slice(0, 60))}`);
        assert.deepEqual([parsed.header, parsed.footer], [null, null]);
    }
    // A name and the page number at either end of a line in the margin
    const { parsed } = await convertPdf(buildPdf(runningPages(3, (page, i) => page.text(72, 796, 'Örnek Hukuk Bürosu').right(523, 796, String(i + 1)), { bottom: 740 })));
    assert.deepEqual(texts(parsed.footer), ['Örnek Hukuk Bürosu']);
    const table = await convertPdf(buildPdf(runningPages(3, (page, i) => page.table([72, 300, 480, 523], [30, 50], [['ÖRNEK A.Ş.', 'KİRA SÖZLEŞMESİ', String(i + 1)]], { size: 9 }))));
    assert.deepEqual(texts(table.parsed.header), ['ÖRNEK A.Ş.→KİRA SÖZLEŞMESİ']);
});

test('rows of names and amounts side by side stay rows, however even their widths', async () => {
    const page = new PdfPage();
    const names = ['Asıl alacak tutarı olan', 'İşlemiş faiz tutarı', 'İhtarname gideri bedeli', 'Vekalet ücreti bedeli', 'Harç ve masraf tutarı', 'Genel toplam tutarı'];
    names.forEach((name, i) => page.text(72, 80 + i * 16, name).text(330, 80 + i * 16, `${i + 1}.000,00 TL olarak hesaplanmıştır`));
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(texts(parsed.elements), names.map((name, i) => `${name}→${i + 1}.000,00 TL olarak hesaplanmıştır`));
    assert.equal(finding(parsed, 'pdfColumns'), null);
});

test('names with what each of them is stay rows', async () => {
    const page = new PdfPage();
    const names = Array.from('ABCDEFG', letter => `Ad Soyad ${letter} kişisi`);
    names.forEach((name, i) => page.text(72, 80 + i * 16, name).text(260, 80 + i * 16, 'davacı tanığı olarak dinlendi'));
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(texts(parsed.elements), names.map(name => `${name}→davacı tanığı olarak dinlendi`));
});

test('the name of a chapter in the margin of its own pages isn\'t the header of the others', async () => {
    const names = ['Birinci Bölüm', 'Birinci Bölüm', 'İkinci Bölüm', 'İkinci Bölüm', 'İkinci Bölüm'];
    const { parsed } = await convertPdf(buildPdf(runningPages(5, (page, i) => page.text(72, 45, names[i], { size: 9 }), { length: 2600 })));
    assert.equal(parsed.header, null);
    const written = texts(parsed.elements);
    assert.deepEqual(written.filter(text => names.includes(text)), names);
    assert.equal(written.length, 6, 'the text runs on over the pages');
});

test('a page that ends early is followed by a page break, also before a long paragraph', async () => {
    const pages = [0, 1].map(i => {
        const page = new PdfPage();
        page.paragraph(80, prose(`Metin${i}`, 250));
        return page;
    });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.equal(texts(parsed.elements)[1], '<break>');
});

test('a signature on the page after footnotes that have ended isn\'t one of them', async () => {
    const pages = runningPages(2, (page, i) => {
        page.line(72, 700, 216, 700);
        page.text(72, 714, i === 0 ? '1 Dipnot burada biter.' : 'Kiracı (imza)', { size: 10 });
    }, { bottom: 680 });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.equal(finding(parsed, 'pdfFootnotes').count, 1);
    assert.match(texts(parsed.elements).at(-1), /^1 Dipnot/);
});
