const { test } = require('node:test');
const assert = require('node:assert/strict');
const { assertOffsetsInBounds } = require('./helpers');
const { PdfPage, buildPdf, convertPdf, widthOf } = require('./helpers/pdf');

// The rows, blanks, labels and headings of ordinary legal documents, set the way LibreOffice, browsers
// and spreadsheets draw them: what stands beside what, and where a paragraph ends.

const textOf = paragraph => (paragraph.runs || []).map(run => (run.type === 'tab' ? '→' : run.type === 'image' ? '[image]' : run.text)).join('');
const written = parsed => Array.from(parsed.elements).filter(element => element.type === 'paragraph' && textOf(element) !== '');
const texts = parsed => written(parsed).map(textOf);
const find = (parsed, start) => written(parsed).find(paragraph => textOf(paragraph).startsWith(start));
/** Alignment, left, first line and right indent, to the point */
const layoutOf = paragraph => [paragraph.alignment, ...[paragraph.leftIndent, paragraph.firstLineIndent, paragraph.rightIndent].map(value => Math.round(value || 0))];

async function convert(...pages) {
    const result = await convertPdf(buildPdf(pages));
    assertOffsetsInBounds(result);
    return result.parsed;
}

const BODY = 'Kiracı taşınmazı teslim aldığı tarihten beri aidatları ödememiş ve yapılan uyarılara karşın borcunu kapatmamıştır. ' +
    'Yönetim kurulu bu nedenle icra takibi başlatmış, borçlu ise takibe süresi içinde itiraz etmiştir. İtirazın iptali için bu dava açılmıştır.';
const RIGHT = 523;

/** A line with its spaces stretched to the right margin, as justified text is */
function justified(page, x, y, text, { right = RIGHT, ...options } = {}) {
    return page.text(x, y, text, { wordSpacing: (right - x - widthOf(text, 12)) / (text.split(' ').length - 1), ...options });
}

// ---- Blanks and spaces drawn over text --------------------------------------------------------

test('a blank drawn before a column of the next text is kept, short of the tab', async () => {
    const page = new PdfPage();
    page.paragraph(80, BODY, { right: RIGHT });
    // An underlined tab, as LibreOffice draws it: spaces, and a line that ends a little before the next text
    const row = (y, label, next) => {
        const from = 72 + widthOf(label, 12);
        page.text(72, y, label).text(from, y, ' '.repeat(40)).line(from, y + 1.5, 280, y + 1.5).text(300, y, next);
    };
    row(200, 'Kefil :', 'Baba adı');
    row(220, 'Doğum yeri :', 'Meslek');
    const [, first, second] = texts(await convert(page));
    assert.match(first, /^Kefil : ?_{27,29}→Baba adı$/);
    assert.match(second, /^Doğum yeri : ?_{22,24}→Meslek$/);
});

test('a blank typed as underlined spaces in a table\'s cell is kept', async () => {
    const page = new PdfPage().table([72, 320, 520], [185, 207, 229], []);
    [['Kefil :', 200], ['Telefon :', 222]].forEach(([label, y]) => {
        const from = 77 + widthOf(label, 12);
        page.text(77, y, label).text(from, y, ' '.repeat(50)).line(from, y + 1.5, 290, y + 1.5).text(325, y, 'Baba adı');
    });
    const { parsed } = await convertPdf(buildPdf([page]));
    const cells = [...parsed.elements].find(({ type }) => type === 'table').rows.map(row => row.cells.map(cell => cell.paragraphs.map(textOf).join('|')));
    cells.forEach(([label, next]) => {
        assert.match(label, /^(?:Kefil|Telefon) : ?_{26,30}$/);
        assert.equal(next, 'Baba adı');
    });
});

test('a tab under underlined text stays a tab', async () => {
    const page = new PdfPage();
    for (const [i, name] of ['Kemal Durukan', 'Selin Aras'].entries()) {
        const y = 100 + i * 20;
        page.text(72, y, 'BORÇLU:').text(200, y, name).line(72, y + 1.5, 200 + widthOf(name, 12), y + 1.5);
    }
    assert.deepEqual(texts(await convert(page)), ['BORÇLU:→Kemal Durukan', 'BORÇLU:→Selin Aras']);
});

test('spaces drawn over letters, for the line under them, part no word', async () => {
    const page = new PdfPage();
    page.paragraph(80, BODY, { right: RIGHT });
    // The first digits, spaces over them for their underline, and the rest of the amount
    const amount = (x, y, start, rest) => page.text(x, y, start).text(x - 0.1, y, '  ').text(x + widthOf(start, 12), y, rest);
    page.text(72, 200, 'Toplam');
    amount(400, 200, '14', '.937,35');
    page.text(72, 220, 'Bedel').text(72 + widthOf('Bedel', 12), 220, ' ');
    amount(72 + widthOf('Bedel ', 12), 220, '12.', '500,00 TL ödenmiştir.');
    const [, total, sentence] = texts(await convert(page));
    assert.equal(total, 'Toplam→14.937,35');
    assert.equal(sentence, 'Bedel 12.500,00 TL ödenmiştir.');
});

// ---- Rows without lines ------------------------------------------------------------------------

/** Rows of a label at 72 and the lines of its value at 200, `leading` apart; the label as far under the first line as `place` says */
function labelledRows(page, rows, place, { leading = 14, between = 22 } = {}) {
    let y = 100;
    for (const [label, ...value] of rows) {
        page.text(72, y + place(value.length - 1) * leading, label);
        value.forEach((text, i) => page.text(200, y + i * leading, text));
        y += (value.length - 1) * leading + between;
    }
    return page;
}

const PARTY_ROWS = [
    ['Başvuranın adı', 'Nergis Akarsu'],
    ['Tebligat adresi', 'Örnek Mahallesi, Zeytinlik Caddesi, Martı Sokak, Gökkuşağı', 'Sitesi B Blok No: 14 Daire 9, Örnekşehir'],
    ['Başvuru konusu', 'Tahliye taahhüdüne dayalı olarak başlatılan takibe borçlunun', 'yaptığı itirazın kaldırılması ile taşınmazın boşaltılması ve', 'yargılama giderlerinin borçludan alınması.'],
    ['Telefon', '0500 000 00 00']
];

test('a label in the middle of its value\'s lines, or level with the last, comes before them', async () => {
    for (const place of [last => last / 2, last => last]) {
        const parsed = await convert(labelledRows(new PdfPage(), PARTY_ROWS, place));
        assert.equal(texts(parsed).join(' '), PARTY_ROWS.map(([label, ...value]) => `${label}→${value.join(' ')}`).join(' '));
        assert.equal(texts(parsed)[1], `Tebligat adresi→${PARTY_ROWS[1].slice(1).join(' ')}`);
    }
});

// Rows with nothing between them but the lines' own distance, and a paragraph right over and under them
const TIGHT_ROWS = [
    ['Kargo', 'Bilirkişi raporunun ve eklerinin noter aracılığıyla karşı tarafa gönderilmesi için yapılan gider', '137,45'],
    ['Keşif', 'Araç ücreti', '1.274,90'],
    ['Harç', 'Dosyanın istinaf incelemesine gönderilmesi sırasında peşin yatırılan harcın ve posta giderinin toplamı olarak ödenen ve makbuzu eklenen tutar', '412,35'],
    ['Vekâlet', 'Vekâletnamenin onaylı örneği için baroya ve notere ayrıca ödenen bedel', '549,80']
];
const wrap = (text, width) => text.split(' ').reduce((lines, word) => {
    const longer = `${lines[lines.length - 1]} ${word}`.trim();
    return widthOf(longer, 12) <= width ? [...lines.slice(0, -1), longer] : [...lines, word];
}, ['']);
function tightRows(place, labelSize = 12) {
    const page = new PdfPage();
    let y = page.paragraph(72, BODY, { right: RIGHT, leading: 14 });
    for (const [label, text, amount] of TIGHT_ROWS) {
        const value = wrap(text, 310);
        page.text(72, y + place(value.length - 1) * 14, label, { size: labelSize });
        page.text(RIGHT - widthOf(amount, 12), y + place(value.length - 1) * 14, amount);
        value.forEach((line, i) => page.text(130, y + i * 14, line));
        y += value.length * 14;
    }
    page.paragraph(y, BODY, { right: RIGHT, leading: 14 });
    return page;
}

test('labels and amounts in the middle or at the foot of rows without space between them stand on their rows\' first lines', async () => {
    for (const [place, size] of [[last => last / 2, 12], [last => last / 2, 10], [last => last, 12], [last => last, 10]]) {
        const found = texts(await convert(tightRows(place, size)));
        const pool = found.join(' ').replace(/→/g, ' ');
        const rows = TIGHT_ROWS.map(([label, text, amount]) => wrap(text, 310).flatMap((line, i) => (i === 0 ? [label, line, amount] : [line])).join(' '));
        assert.ok(pool.includes(`${rows.join(' ')} ${BODY}`), `${size}: ${pool}`);
        for (const [label] of TIGHT_ROWS) assert.ok(found.some(text => text.startsWith(`${label}→`)), label);
    }
});

test('names beside amounts, the marks of a list and a column of prose aren\'t taken for labels of rows', async () => {
    // Amounts with one right edge, of which the first two have the longest name before them on their own lines
    const amounts = new PdfPage();
    const ROWS = [['Noter masrafı (1 Ekim 2014)', '708,02'], ['Eksik iş bedeli', '91.922,78'], ['Posta gideri (06/04/2018)', '36.645,13'], ['Eksik iş bedeli', '553,11'], ['Toplam', '129.829,04']];
    ROWS.forEach(([name, amount], i) => {
        const [from, to] = [72 + widthOf(name, 12), RIGHT - widthOf(amount, 12)];
        const dots = i % 2 === 0 ? '.'.repeat(Math.floor((to - from) / 3)) : '';
        amounts.text(72, 80 + i * 15.8, name + dots).text(to, 80 + i * 15.8, amount);
    });
    const pool = texts(await convert(amounts)).join(' ').replace(/[→.]{2,}| ?→/g, ' ');
    let at = -1;
    for (const word of ROWS.flat()) {
        assert.ok(pool.indexOf(word, at + 1) > at, `${word}: ${pool}`);
        at = pool.indexOf(word, at + 1);
    }
    // The second paragraph of the left column begins a line under that of the right one
    const prose = new PdfPage();
    const [LEFT, SECOND] = [{ left: 72, right: 287, leading: 14, justify: true }, { left: 308, right: 523, leading: 14, justify: true }];
    const [first, second] = [BODY.slice(0, BODY.indexOf(' Yönetim')), BODY.slice(BODY.indexOf('Yönetim'))];
    prose.paragraph(prose.paragraph(80, `Önce belirtelim ki borç uzun süredir muaccel hâldedir. ${first}`, LEFT) + 4, `İki. ${second}`, LEFT);
    prose.paragraph(prose.paragraph(80, first, SECOND) + 4, `Dört. ${second}`, SECOND);
    assert.deepEqual(texts(await convert(prose)).map(text => text.split(' ')[0]), ['Önce', 'İki.', 'Kiracı', 'Dört.']);
    const list = new PdfPage();
    ['İhtarname ve tebliğ şerhi örneği', 'Servis formu', 'Mesaj dökümü', 'Teslim tutanağı'].forEach((text, i) => list.text(118, 80 + i * 14, text).text(90, 80 + i * 14, i === 0 ? '' : 'o'));
    const items = texts(await convert(list)).join('|').replace(/→/g, ' ');
    assert.match(items, /şerhi örneği\|o Servis formu\|o Mesaj dökümü\|o Teslim tutanağı$/);
});

test('columns of prose set half a line apart, and a value under two labels, keep their places', async () => {
    const page = new PdfPage();
    const column = (x, y, words) => Array.from({ length: 5 }, (_, i) => page.text(x, y + i * 14, `${words} ${i}`));
    column(72, 100, 'sol taraftaki yazının satırı');
    column(320, 107, 'sağ taraftaki yazının satırı');
    const pool = texts(await convert(page)).join(' ');
    for (const side of ['sol', 'sağ']) assert.deepEqual([...pool.matchAll(new RegExp(`${side} taraftaki yazının satırı (\\d)`, 'g'))].map(match => match[1]), ['0', '1', '2', '3', '4']);
    // The last line of the name's column is the next label's own
    const rows = new PdfPage().text(72, 100, 'Davacı').text(200, 100, 'Kemal Durukan,').text(200, 114, 'emekli öğretmen').text(72, 128, 'Davalı').text(200, 128, 'Selin Aras Gökçe');
    assert.match(texts(await convert(rows)).join('|'), /^Davacı→Kemal Durukan,.emekli öğretmen\|Davalı→Selin Aras Gökçe$/);
});

test('rows set from the top, close under each other, keep their numbers and their cells', async () => {
    const rows = [['1', ['Kiracı bedeli her ayın beşinci', 'gününe kadar yatırır.'], ['Kiracı bedeli her ayın birinci', 'günü öder.']],
        ['2', ['Kiraya veren onarımları otuz gün', 'içinde kendisi yaptırır.'], ['Onarımlar on beş gün içinde olur,', 'aksi halde kiracı bunları', 'kiradan düşer.']],
        ['3', ['Sözleşme bir yıl süreyle yapılmış', 'olup yenilenmez.'], ['Sözleşme iki yıl sürelidir ve', 'bir yıl daha uzar.']]];
    const draw = page => {
        let y = 100;
        for (const [number, ...cells] of rows) {
            page.text(90, y, number, { size: 11 });
            cells.forEach((lines, i) => lines.forEach((line, k) => page.text(130 + i * 200, y + k * 12.7, line, { size: 11 })));
            y += Math.max(...cells.map(lines => lines.length)) * 12.7;
        }
        return y;
    };
    // With lines only over, under and below the heading, it is a table all the same
    const page = new PdfPage().text(80, 82, 'Madde', { size: 11 }).text(130, 82, 'Mevcut Hüküm', { size: 11 }).text(330, 82, 'Önerilen Hüküm', { size: 11 });
    const end = draw(page);
    for (const y of [70, 87, end - 7]) page.line(72, y, 523, y);
    const { parsed } = await convertPdf(buildPdf([page]));
    const table = [...parsed.elements].find(({ type }) => type === 'table');
    assert.deepEqual(Array.from(table.rows, row => Array.from(row.cells, cell => Array.from(cell.paragraphs, textOf).join(' '))).slice(1),
        rows.map(cells => cells.map(lines => [].concat(lines).join(' '))));
    // Without any lines each number stays with its own row, and the texts beside each other aren't mixed
    const plain = new PdfPage();
    draw(plain);
    const [open, ...others] = [...(await convertPdf(buildPdf([plain]))).parsed.elements].filter(({ type }) => type === 'table');
    assert.equal(others.length, 0);
    assert.deepEqual(Array.from(open.rows, row => Array.from(row.cells, cell => Array.from(cell.paragraphs, textOf).join(' '))), rows.map(cells => cells.map(lines => [].concat(lines).join(' '))));
});

test('a paragraph over the whole width stays whole over two columns, wherever its words start', async () => {
    const page = new PdfPage();
    // In its two lines a word, or a letter in one, stands right at the second column's edge
    const lines = ['Taraflar bugün burada toplanarak aşağıdaki hususlarda anlaşmaya varmış olup', 'bunları birlikte imzalamış ve birer örneğini almışlardır, ayrıca noterdedir.'];
    const at = (line, x) => { let width = 72; for (const char of line) { if (width >= x) break; width += widthOf(char, 12); } return width; };
    const edge = at(lines[0], 300);
    page.text(72, 80, lines[0]).text(72 + edge - at(lines[1], edge - 6), 94, lines[1]);
    page.paragraph(114, BODY, { left: 72, right: edge - 18, justify: true });
    page.paragraph(114, BODY.replace('Kiracı', 'Komşu'), { left: edge, right: RIGHT, justify: true });
    assert.equal(texts(await convert(page))[0], lines.join(' '));
});

test('a paragraph wider than its column, right up to the next one, isn\'t mixed with it', async () => {
    for (const reach of [306, 311]) {
        const page = new PdfPage();
        const start = page.paragraph(80, BODY, { left: 72, right: 285, justify: true, leading: 14 });
        const wide = 'Dava, sol sütunda duran ve daha geniş yazılmış bir paragraftır; satırları yandaki sütunun kenarına kadar gelir ve orada biter, ama onunla karışmaz ve bütün kalır.';
        page.paragraph(start + 6, wide, { left: 72, right: reach, justify: true, leading: 14 });
        page.paragraph(80, `Sağdaki ${BODY} ${BODY.replace('Kiracı', 'Komşu')}`, { left: 312, right: RIGHT, justify: true, leading: 14 });
        const own = texts(await convert(page));
        assert.deepEqual(own, [BODY, wide, `Sağdaki ${BODY} ${BODY.replace('Kiracı', 'Komşu')}`]);
    }
});

test('a value of several lines goes on under its tab, though its column ends before the margin', async () => {
    const page = new PdfPage().text(72, 80, 'Bilgiler aşağıda bir bir yazılmış olup hepsi başvuranın kendi beyanına dayanmaktadır ve denetlenmemiştir.');
    page.text(72, 110, 'Konu').text(200, 110, 'Tahliye taahhüdüne dayalı olarak başlatılan bir takibe');
    page.text(200, 124, 'borçlunun yaptığı itirazın kaldırılması.').text(72, 146, 'Telefon').text(200, 146, '0500 000 00 00');
    const own = texts(await convert(page));
    assert.deepEqual(own.slice(-2), ['Konu→Tahliye taahhüdüne dayalı olarak başlatılan bir takibe borçlunun yaptığı itirazın kaldırılması.', 'Telefon→0500 000 00 00']);
});

test('an amount ends its row, and the rest of the description comes after it', async () => {
    const page = new PdfPage().text(72, 80, 'Giderler aşağıdadır:');
    const rows = [['Kazan dairesinin bakımı ve borularının değiştirilmesi', '13.400,00 TL', 'için ödenen bedel'], ['Çatı onarımı', '875,50 TL'], ['Ortak alan aydınlatmasının yenilenmesi nedeniyle', '48.990,00 TL', 'yapılan harcama']];
    let y = 100;
    for (const [text, amount, rest] of rows) {
        page.text(72, y, text).text(512 - widthOf(amount, 12), y, amount);
        if (rest) page.text(72, y += 14, rest);
        y += 14;
    }
    assert.deepEqual(texts(await convert(page)).slice(1), rows.flatMap(([text, amount, rest]) => [`${text}→${amount}`, ...(rest ? [rest] : [])]));
});

test('a row\'s number and its date, drawn hardly apart, stay two', async () => {
    const page = new PdfPage();
    for (let i = 1; i <= 5; i++) page.text(72, 80 + i * 16, String(i)).text(79.5, 80 + i * 16, `0${i}.0${i}.2021`).text(180, 80 + i * 16, 'Noter masrafı').text(400, 80 + i * 16, `${i}50,00`);
    assert.deepEqual(texts(await convert(page)).map(text => text.replace('→', ' ')), Array.from({ length: 5 }, (_, i) => `${i + 1} 0${i + 1}.0${i + 1}.2021 Noter masrafı→${i + 1}50,00`));
});

test('digits in columns of their own are not one number, those typed letter by letter are', async () => {
    const spaced = (page, x, y, digits, step) => Array.from(digits).forEach((digit, i) => page.text(x + i * step, y, digit));
    for (const step of [20, 14]) {
        const page = new PdfPage().text(72, 80, 'Kamyon').text(72, 98, 'Minibüs');
        spaced(page, 180, 80, '503124', step);
        spaced(page, 180, 98, '442015', step);
        assert.deepEqual(texts(await convert(page)), ['Kamyon→5→0→3→1→2→4', 'Minibüs→4→4→2→0→1→5']);
    }
    const page = new PdfPage().text(72, 80, 'Kimlik No:').text(72, 98, 'Vergi No:');
    spaced(page, 180, 80, '10000000146', 14);
    spaced(page, 180, 98, '1234567890', 14);
    assert.deepEqual(texts(await convert(page)), ['Kimlik No:→10000000146', 'Vergi No:→1234567890']);
});

test('a date typed letter by letter stays one, and digits after labels are not torn apart by tabs', async () => {
    const page = new PdfPage().text(72, 80, 'Başlangıç :').text(72, 98, 'Bitiş :').text(72, 116, 'Posta kodu :').text(72, 134, 'Dosya no :');
    [['14032024', 80], ['01122025', 98], ['34710', 116], ['06420', 134]].forEach(([digits, y]) => Array.from(digits).forEach((digit, i) => page.text(160 + i * 14, y, digit)));
    const [from, to, code, number] = texts(await convert(page));
    assert.deepEqual([from, to].map(text => text.replace('→', ' ')), ['Başlangıç : 14032024', 'Bitiş : 01122025']);
    assert.match(code, /^Posta kodu :.3 ?4 ?7 ?1 ?0$/);
    assert.match(number, /^Dosya no :.0 ?6 ?4 ?2 ?0$/);
});

test('a list item whose spaces are stretched nearly as wide as the gap after its number has its tab', async () => {
    const items = ['Balkondaki sızıntı nedeniyle alt kattaki dairenin tavanı', 'Kiracı aidatları teslimden beri ödememiş, uyarılar da', 'Yönetim kurulu bu nedenle icra takibi başlatmış, borçlu'];
    const page = new PdfPage();
    items.forEach((item, i) => {
        const y = 80 + i * 40;
        // Spaces of 7.3 points, a gap of 9
        page.text(72, y, `${i + 1}.`).text(93, y, item, { wordSpacing: 4.3 });
        justified(page, 93, y + 14, 'zarar görmüş, bunun üzerine belirlenen bedel ödenmemiştir.', { right: 93 + widthOf(item, 12) + 4.3 * (item.split(' ').length - 1) });
    });
    const found = texts(await convert(page));
    assert.deepEqual(found.map(text => text.slice(0, 4)), items.map((item, i) => `${i + 1}.→${item[0]}`));
});

// ---- Where a paragraph ends ----------------------------------------------------------------------

test('a line ending in an abbreviation goes on with the number after it', async () => {
    // Text that isn't justified, in a document that is, with a first line that reaches the edge by chance
    const lines = ['Taraflar arasındaki sözleşme ve eki olan belgeler teslim edilmiş olup', 'bunun bedelini ayrıca ödemiştir. 3460 sayılı İcra İflas Kanun m.', '208/4 gereğince idare teminatı iade eder.'];
    const right = 72 + widthOf(lines[0], 12);
    const page = new PdfPage();
    const end = page.paragraph(80, `${BODY} ${BODY}`, { right, justify: true }) + 10;
    lines.forEach((line, i) => page.text(72, end + i * 14, line));
    page.paragraph(end + 52, `${BODY} ${BODY}`, { right, justify: true });
    assert.equal(texts(await convert(page))[1], lines.join(' '));
});

test('lines to fill in up to the margin stay apart, a blank inside a sentence doesn\'t part it', async () => {
    for (const sign of ['.', '_']) {
        const page = new PdfPage();
        const end = page.paragraph(80, BODY, { right: RIGHT, justify: true });
        const labels = ['Adı Soyadı :', 'Adresi :', 'E-posta adresi :'].map(label => `${label} ${sign.repeat(Math.floor((RIGHT - 72 - widthOf(`${label} `, 12)) / 6))}`);
        labels.forEach((label, i) => page.text(72, end + i * 14, label));
        page.text(72, end + 42, 'AÇIKLAMALAR', { font: 'B' });
        assert.deepEqual(texts(await convert(page)).slice(1), [...labels, 'AÇIKLAMALAR']);
    }
    const page = new PdfPage();
    const first = `Kiralanan yerin aylık bedeli ${'.'.repeat(46)}`;
    page.text(72, 80, first).text(72, 94, 'lira olup her ayın beşinci gününe kadar kiraya verenin hesabına yatırılır.');
    assert.equal(texts(await convert(page)).length, 1);
});

test('stretched lines that were ended by hand stay lines, with ordinary spaces', async () => {
    const page = new PdfPage();
    const end = page.paragraph(80, BODY, { right: RIGHT, justify: true });
    const lines = ['Tutanağı düzenleyen görevliler', 'Selçuk Durukan, yangın uzmanı', 'Selin Aras'];
    lines.forEach((line, i) => justified(page, 72, end + 10 + i * 14, line));
    page.text(72, end + 52, 'Kat maliki Kemal Örnek');
    assert.deepEqual(texts(await convert(page)).slice(1), [...lines, 'Kat maliki Kemal Örnek']);
});

test('names spread evenly over the width keep their tabs', async () => {
    const page = new PdfPage();
    for (const y of [80, 94]) justified(page, 72, y, 'Bayilik ilişkisi imzalanan çerçeve metinle kurulmuş ve yıllarca sürmüştür, itiraz');
    page.text(72, 108, 'edilmemiştir.');
    const spread = (y, names) => {
        const gap = (RIGHT - 72 - names.reduce((all, name) => all + widthOf(name, 12), 0)) / (names.length - 1);
        let x = 72;
        for (const name of names) { page.text(x, y, name); x += widthOf(name, 12) + gap; }
    };
    spread(140, ['Başkan', 'Üye', 'Üye', 'Kâtip']);
    spread(170, ['Davacı', 'Davalı', 'Vekil']);
    assert.deepEqual(texts(await convert(page)).slice(-2), ['Başkan→Üye→Üye→Kâtip', 'Davacı→Davalı→Vekil']);
});

test('a heading in bold of two lines after a full line is a paragraph of its own', async () => {
    const page = new PdfPage();
    page.text(72, 80, 'Bayilik ilişkisi imzalanan çerçeve metinle kurulmuş ve yıllarca sürmüş olmasına');
    page.text(72, 94, 'rağmen teslim edilen ürünlerin bedeli makbuzlara karşın eksik hesaplanmış oldu.');
    const HEADING = 'Hukuki Nedenler ile Dayanak Gösterilen Mevzuat Hükümleri ve Yargısal Kararların Dökümü';
    wrap(HEADING, RIGHT - 72).forEach((line, i) => page.text(72, 108 + i * 14, line, { font: 'B' }));
    page.paragraph(136, BODY, { right: RIGHT, leading: 14 });
    assert.equal(texts(await convert(page))[1], HEADING);
});

test('a sentence in bold that fills a line stays in its paragraph, a heading in bold doesn\'t', async () => {
    const page = new PdfPage();
    page.text(72, 80, 'Bayilik ilişkisi imzalanan çerçeve metinle kurulmuş ve yıllarca sürmüştür.');
    page.text(72, 94, 'Teslim edilen ürünün bedeli makbuzlara rağmen eksik hesaplanmıştır, usulsüz.', { font: 'B' });
    page.text(72, 108, 'Bilirkişi raporu bu yöndedir ve taraflarca da ayrıca kabul edilmiş durumdadır.');
    page.text(72, 122, 'Bu nedenle fark ödenmelidir.');
    assert.equal(texts(await convert(page)).length, 1);
    // The bold sentence can end within the next line as well
    const within = new PdfPage();
    within.text(72, 80, 'Bayilik ilişkisi imzalanan çerçeve metinle kurulmuş ve yıllarca sürmüştür.');
    within.text(72, 94, 'Teslim edilen ürünün bedeli makbuzlara ve kayıtlara rağmen bugün eksik', { font: 'B' });
    within.text(72, 108, 'hesaplanmıştır.', { font: 'B' }).text(72 + widthOf('hesaplanmıştır. ', 12) * 1.12, 108, 'Rapor bu yöndedir ve taraflarca da ayrıca kabul edilmiştir.');
    assert.equal(texts(await convert(within)).length, 1);
    const headed = new PdfPage().text(72, 80, 'AÇIKLAMALAR:', { font: 'B' });
    headed.paragraph(94, BODY, { right: RIGHT });
    assert.deepEqual(texts(await convert(headed)), ['AÇIKLAMALAR:', BODY]);
});

// ---- Edges, indents and spacing --------------------------------------------------------------------

test('hanging items that fill the page show its left margin', async () => {
    const page = new PdfPage().text(297.5 - widthOf('BEYAN DİLEKÇESİ', 12) / 2, 80, 'BEYAN DİLEKÇESİ', { font: 'B' });
    let y = 110;
    for (const [number, text] of [['1.', BODY], ['2.', 'Komşu parselden taşan duvar, krokiye göre 1,85 metre içeri girmiştir.'], ['3.', BODY]]) {
        page.text(72, y, number);
        if (text !== BODY) justified(page, 93, y, text, { right: 519 });
        y = text === BODY ? page.paragraph(y, text, { left: 93, right: 523.28, justify: true }) + 6 : y + 20;
    }
    const parsed = await convert(page);
    assert.equal(find(parsed, 'BEYAN').alignment, 'center');
    assert.deepEqual(layoutOf(find(parsed, '3.')), ['justify', 21, -21, 0]);
});

test('a quotation of two justified lines, set in on both sides, is one paragraph', async () => {
    const page = new PdfPage();
    const end = page.paragraph(80, BODY, { right: RIGHT, justify: true });
    justified(page, 114, end + 6, 'Taşınmazın satışına ilişkin bedelin tamamını banka', { right: RIGHT - 42 });
    page.text(114, end + 20, 'Şubesine yatırmıştır.');
    page.paragraph(end + 44, BODY, { right: RIGHT, justify: true });
    const parsed = await convert(page);
    assert.equal(texts(parsed).length, 3);
    assert.deepEqual(layoutOf(find(parsed, 'Taşınmazın')), ['justify', 42, 0, 42]);
});

test('one space narrowed by the kerning of its letters doesn\'t hide that a line is justified', async () => {
    const page = new PdfPage();
    const end = page.paragraph(80, BODY, { right: RIGHT, justify: true });
    const words = 'Ek süre istenmiştir ve Yayınevi adını ilk baskıdan silip bedelini'.split(' ');
    let x = 114;
    for (const [i, word] of words.entries()) {
        page.text(x, end + 6, word);
        x += widthOf(word, 12) + (i === 3 ? 2.8 : 3.6);
    }
    assert.ok(RIGHT - x > 24, 'the next word would have had room');
    page.text(114, end + 20, '%7 oranında kesmiştir.');
    page.paragraph(end + 44, BODY, { right: RIGHT, justify: true });
    const parsed = await convert(page);
    assert.equal(texts(parsed)[1], `${words.join(' ')} %7 oranında kesmiştir.`);
});

test('rows of dots that run up to an amount stay apart, the total in bold too', async () => {
    const page = new PdfPage();
    page.paragraph(80, BODY, { right: RIGHT, justify: true });
    const row = (y, label, amount, font) => {
        // A little short of the edge, so that the dots stay in the text
        const dots = Math.floor((RIGHT - 8 - 72 - widthOf(label + amount, 12)) / widthOf('.', 12));
        page.text(72, y, `${label}${'.'.repeat(dots)}${amount}`, { font });
    };
    const rows = [['Kira farkı', '875,25 TL'], ['Tamirat bedeli', '3.200,00 TL'], ['Ulaşım gideri', '410,00 TL']];
    rows.forEach(([label, amount], i) => row(180 + i * 14, label, amount));
    row(222, 'Genel toplam', '4.485,25 TL', 'B');
    page.text(240, 262, 'C) Olaylar', { font: 'B' });
    const own = texts(await convert(page)).slice(1).map(text => text.replace(/\.{8,}/, ' '));
    assert.deepEqual(own, [...rows.map(cells => cells.join(' ')), 'Genel toplam 4.485,25 TL', 'C) Olaylar']);
});

test('a first line that stands in the middle by chance stays in its paragraph', async () => {
    const page = new PdfPage();
    const y = page.paragraph(80, BODY, { right: RIGHT, justify: true }) + 8;
    // Set in on the right by as much as its first line is on the left
    justified(page, 108, y, 'Kiracı bu konuda yazılı olarak bilgi istemiş ve kendisine süresi', { right: RIGHT - 36 });
    justified(page, 72, y + 14, 'içinde ayrıntılı bir yanıt verilmiştir; dosyada bunun bir örneği vardır', { right: RIGHT - 36 });
    page.text(72, y + 28, 've davalıya da gönderilmiştir.');
    page.paragraph(y + 50, BODY, { right: RIGHT, justify: true });
    const parsed = await convert(page);
    assert.equal(texts(parsed).length, 3);
    assert.deepEqual(layoutOf(find(parsed, 'Kiracı bu')), ['justify', 0, 36, 36]);
});

test('a letter drawn on its own a little apart, in name after name, stays in its word', async () => {
    const page = new PdfPage();
    page.paragraph(80, BODY, { right: RIGHT, justify: true });
    ['mer Örnek', 'mer Deneme', 'mer Taslak'].forEach((name, i) => page.text(72, 180 + i * 30, 'Ö').text(72 + widthOf('Ö', 12) + 1.6, 180 + i * 30, name));
    assert.deepEqual(texts(await convert(page)).slice(1), ['Ömer Örnek', 'Ömer Deneme', 'Ömer Taslak']);
});

test('a heading over rows without lines is a paragraph of its own, however many columns they fill', async () => {
    const page = new PdfPage();
    page.paragraph(80, BODY, { right: RIGHT });
    for (const [x, text] of [[80, 'No'], [140, 'Tarih'], [250, 'Açıklama'], [390, 'Belge No'], [455, 'Gider']]) page.text(x, 180, text, { font: 'B' });
    const rows = [['1.1.2021', 'Kargo gideri', '', '137,45'], ['2.2.2021', 'Keşif ücreti', 'M-701', '274,90'], ['3.3.2021', 'Noter masrafı', 'M-702', '549,80']];
    rows.forEach((cells, i) => [94, 160, 395, 455].forEach((x, k) => cells[k] && page.text(x, 194 + i * 14, cells[k])));
    assert.deepEqual(texts(await convert(page)).slice(1), ['No→Tarih→Açıklama→Belge No→Gider', ...rows.map(cells => cells.filter(Boolean).join('→'))]);
});

test('a heading in the middle between two paragraphs set in alike stays centered', async () => {
    const page = new PdfPage();
    let y = page.paragraph(80, BODY, { right: RIGHT, justify: true });
    for (const heading of ['I. YARGILAMA', 'II. ZAMANAŞIMI', 'III. SONUÇ']) {
        page.text((72 + RIGHT - widthOf(heading, 12)) / 2, y + 8, heading, { font: 'B' });
        y = page.paragraph(y + 24, BODY, { left: 100, right: 495, justify: true });
    }
    page.paragraph(y + 8, BODY, { right: RIGHT, justify: true });
    const parsed = await convert(page);
    assert.deepEqual(['I. ', 'II. ', 'III. '].map(start => find(parsed, start).alignment), ['center', 'center', 'center']);
});

test('a centered heading that starts at a tab\'s place by chance stays centered', async () => {
    const page = new PdfPage();
    const [first, second] = ['BÖLÜM 1', 'ORGANLAR'];
    const x = text => (72 + RIGHT - widthOf(text, 12)) / 2;
    page.text(72, 60, 'Örnek Vakfı').text(x(second), 60, 'Vakıf Senedi').text(RIGHT - widthOf('2024', 12), 60, '2024');
    page.text(x(first), 100, first, { font: 'B' }).text(x(second), 114, second, { font: 'B' });
    page.paragraph(140, BODY, { right: RIGHT, justify: true });
    const parsed = await convert(page);
    assert.deepEqual([first, second].map(start => layoutOf(find(parsed, start))), [['center', 0, 0, 0], ['center', 0, 0, 0]]);
});

test('list items in a cell that aren\'t justified have no indent on the right', async () => {
    const page = new PdfPage().table([72, 180, 520], [80, 170], []);
    page.text(77, 95, 'Kararlar');
    // The first two end level by chance; the first has one space, and the gap after its number
    ['Yoklama listesi', 'Tüzüğün ek ve no', 'Kapanış'].forEach((text, i) => page.text(185, 95 + i * 16, `${i + 1}.`).text(203, 95 + i * 16, text));
    const { parsed } = await convertPdf(buildPdf([page]));
    const cell = [...parsed.elements].find(({ type }) => type === 'table').rows[0].cells[1];
    assert.deepEqual(Array.from(cell.paragraphs, paragraph => Math.round(paragraph.rightIndent || 0)), [0, 0, 0]);
});

test('labels set closer than the text under them have their own line spacing', async () => {
    const page = new PdfPage();
    const labels = ['Davacı: Kemal Durukan', 'Davalı: Örnek A.Ş.', 'Konu: Navlun bedeli'];
    const end = page.paragraph(80, BODY, { right: RIGHT, justify: true, leading: 20.7 });
    labels.forEach((label, i) => page.text(72, end + i * 13.8, label));
    page.paragraph(end + 41.4, BODY, { right: RIGHT, justify: true, leading: 20.7 });
    const parsed = await convert(page);
    assert.deepEqual(labels.map(label => find(parsed, label).lineSpacing), [1, 1, 1]);
    assert.equal(find(parsed, 'Kiracı').lineSpacing, 1.5);
});

test('raised letters hardly smaller than their line are superscript', async () => {
    const page = new PdfPage();
    const after = widthOf('Taşınmaz 482 m', 12);
    page.text(72, 80, 'Taşınmaz 482 m').text(72 + after, 75.8, '2', { size: 10.8 }).text(72 + after + 8.4, 80, 'alanlıdır.');
    const [paragraph] = written(await convert(page));
    assert.deepEqual(Array.from(paragraph.runs).filter(run => run.superscript).map(run => run.text), ['2']);
});

test('text of a font whose letters have no width stays where it is, and the lines around it too', async () => {
    const page = new PdfPage();
    const line = 'Kat malikleri kurulu toplanmış, asansörün yenilenmesine karar vermiştir.';
    page.text(72, 80, line).text(72, 200, 'Borçlu: Kemal Durukan', { font: 'Z' }).text(72, 240, line);
    const zero = `<< /Type /Font /Subtype /Type1 /BaseFont /Times-Roman /FirstChar 1 /LastChar 255 /Widths [${'0 '.repeat(255)}] /Encoding /WinAnsiEncoding >>`;
    const result = await convertPdf(buildPdf([page], { fonts: { Z: zero } }));
    const own = written(result.parsed);
    assert.equal(textOf(own[0]), line);
    assert.equal(textOf(own[own.length - 1]), line);
    assert.equal(own.length, 3);
});

// ---- Lines that look like others by chance ----------------------------------------------------

/** Words of so many letters in all, parted by so many spaces: a line as wide as a test needs */
function sized(letters, spaces, start = '') {
    const source = `${start}belgesiyledefterkayıtlarındakitutarlarınuyuşmadığıtespitedilerekdurumsatıcıyabildirilmiştir`;
    const each = Math.floor(letters / (spaces + 1));
    return Array.from({ length: spaces + 1 }, (_, i) => source.slice(i * each, i < spaces ? (i + 1) * each : letters)).join(' ');
}

test('an indented first line that ends as far from the edge as it starts stays with its paragraph', async () => {
    const page = new PdfPage();
    const ragged = { right: RIGHT, indent: 28 };
    let y = 80;
    for (const start of ['Birinci', 'İkinci', 'Üçüncü', 'Dördüncü']) y = page.paragraph(y, `${start} ${BODY}`, ragged) + 6;
    for (const next of ['aa', 'Aa']) {
        // Both lines have their middle in the middle of the text: 100 to 496, and 72 to 522
        page.text(100, y, sized(60, 12, 'Son')).text(72, y + 18, sized(70, 10, next)).text(72, y + 36, 'bildirilmiştir.');
        y += 60;
    }
    page.text(100, y, `${sized(60, 12, 'Tek')}.`);
    const own = written(await convert(page));
    assert.deepEqual(own.map(paragraph => paragraph.alignment), Array(7).fill('left'));
    assert.ok(own.every(paragraph => Math.round(paragraph.firstLineIndent) === 28));
});

test('a number that wrapped to the start of a stretched line of a narrow column has no tab after it', async () => {
    const page = new PdfPage();
    const [left, right] = [[72, 280], [315, 523]];
    const lines = [['Site', 'yönetimi', 'aidatlara', 'ilişkin'], ['634', 'sayılı', 'Kanun\u2019un'.replace('\u2019', "'")], ['44.', 'maddesinin', 'birinci', 'bendi'], ['(b)', 'uyarınca', 'takip', 'açmıştır']];
    for (const [from, to] of [left, right]) {
        page.paragraph(80, BODY, { left: from, right: to, justify: true });
        lines.forEach((words, i) => justified(page, from, 250 + i * 18, words.join(' '), { right: to }));
        page.paragraph(322, `ve ${BODY}`, { left: from, right: to, justify: true });
    }
    const all = texts(await convert(page)).join('|');
    assert.ok(all.includes("634 sayılı Kanun'un 44. maddesinin birinci bendi (b) uyarınca takip"), all);
    assert.ok(!all.includes('→'));
});

test('a heading at the top of a page is no part of the sentence that ended the page before', async () => {
    for (const heading of ['C) Teslim Süresinin Hesabı', 'MADDE 12 - TESLİM SÜRESİ']) {
        const [first, second] = [new PdfPage(), new PdfPage()];
        let y = 80;
        while (y < 700) y = first.paragraph(y, BODY, { right: RIGHT, justify: true });
        // One line that fills the width and ends its sentence
        justified(first, 72, y, 'Yukarıdaki hüküm deneme süresi içinde işe alınanlar hakkında da uygulanır.');
        second.text(72, 80, heading, { font: 'B' });
        second.paragraph(98, BODY, { right: RIGHT, justify: true });
        assert.ok(texts(await convert(first, second)).includes(heading));
    }
    // A sentence in bold goes on over the page
    const [first, second] = [new PdfPage(), new PdfPage()];
    let y = 80;
    while (y < 700) y = first.paragraph(y, BODY, { right: RIGHT, justify: true });
    justified(first, 72, y, 'Yukarıdaki hüküm deneme süresi içinde işe alınanlar hakkında uygulanan', { font: 'B' });
    second.text(72, 80, 'Teslim Süresinin Hesabı', { font: 'B' });
    second.paragraph(98, BODY, { right: RIGHT, justify: true });
    assert.ok(texts(await convert(first, second)).some(text => text.endsWith('uygulanan Teslim Süresinin Hesabı')));
});

test('a short line that ends past the right margin is right-aligned, not indented so far that it wraps', async () => {
    const page = new PdfPage();
    page.right(545, 60, 'SAY 2031/04');
    page.paragraph(100, `${BODY} ${BODY}`, { right: RIGHT, justify: true });
    const paragraph = find(await convert(page), 'SAY');
    assert.deepEqual(layoutOf(paragraph), ['right', 0, 0, 0]);
});

test('lines of a signature that start at one place move together where one ends past the right margin', async () => {
    const page = new PdfPage();
    for (const y of [80, 200]) page.paragraph(y, BODY, { right: RIGHT, justify: true });
    ['Kemal Durukan', 'Örnek Barosu', 'Davacı Vekili ve Kefil'].forEach((line, i) => page.text(420, 320 + i * 18, line));
    const own = written(await convert(page)).slice(2);
    assert.equal(own.length, 3);
    const [indent] = own.map(paragraph => paragraph.leftIndent);
    assert.deepEqual(own.map(layoutOf), Array(3).fill(['left', indent, 0, 0]));
    assert.ok(indent > 300 && indent + widthOf('Davacı Vekili ve Kefil', 12) <= RIGHT - 72 + 0.5, String(indent));
});

test('a hyphen before İLE and İLA in capitals stays', async () => {
    const page = new PdfPage();
    page.text(72, 80, 'DAVALININ ÖDEMEDİĞİ KİRA VE AİDAT BEDELİNİN TÜMÜYLE FAİZİ, ANAPARA-').text(72, 98, 'İLE GECİKME ZAMMI TALEBİMİZİN KABULÜNE KARAR VERİLMESİ İSTENİR, ÜÇ-').text(72, 116, 'İLA BEŞ GÜN İÇİNDE.');
    const all = texts(await convert(page)).join(' ');
    assert.ok(all.includes('ANAPARA- İLE') && all.includes('ÜÇ- İLA'), all);
});

test('a word of more than three letters is not split before ile, also where the document splits its words', async () => {
    const page = new PdfPage();
    const ends = [['tasar-', 'ruf'], ['karşı-', 'lık'], ['yarı-', 'yıl'], ['ödeme-', 'nin'], ['ALACAK-', 'İLE'], ['alt-', 'ila'], ['ANAPARA-', 'İLE']];
    ends.forEach(([end, start], i) => page.spread(72, 80 + i * 42, `${i + 1}. maddede davacı tarafın açık beyanı ile dosyaya sunulan ${end}`, { spacing: 0, gap: 3 }).text(72, 98 + i * 42, `${start} yönünden talepler incelendi.`));
    const all = texts(await convert(page)).join(' ');
    assert.ok(['tasarruf', 'karşılık', 'ALACAK- İLE', 'alt- ila', 'ANAPARA- İLE'].every(text => all.includes(text)), all);
});

test('raised letters as large as their line are superscript, a line set higher as a whole isn\'t', async () => {
    const page = new PdfPage();
    const after = widthOf('Taşınmaz 482 m', 12);
    page.text(72, 80, 'Taşınmaz 482 m').text(72 + after, 74.7, '2', { size: 11.8 }).text(72 + after + 9, 80, 'alanlıdır.');
    page.text(72, 110, 'Tutar').text(72 + widthOf('Tutar ', 12), 106.6, '125 TL');
    page.text(72, 140, 'Bedel').text(72 + widthOf('Bedel', 12) + 1, 136.7, '125');
    const own = written(await convert(page));
    assert.deepEqual(own.map(paragraph => Array.from(paragraph.runs).filter(run => run.superscript).map(run => run.text)), [['2'], [], []]);
});

test('justified lines whose spaces were hardly changed are justified, ragged ones as long aren\'t', async () => {
    const lines = ['Taraflar arasındaki sözleşme bir yıl için düzenlenmiş olup taşınmaz ocak', 'ayında kiracıya teslim edilmiştir ve anahtarlar tutanakla verilmiştir bu'];
    for (const isSet of [true, false]) {
        const page = new PdfPage();
        page.text(72, 80, sized(70, 10, 'Kira'));
        const set = (y, text, right) => (isSet ? justified(page, 72, y, text, { right }) : page.text(72, y, text));
        lines.forEach((text, i) => set(120 + i * 14, text, 72 + widthOf(lines[0], 12) + 1.5));
        page.text(72, 148, 'nedenle dava açılmıştır.');
        const paragraph = find(await convert(page), 'Taraflar');
        assert.equal(paragraph.alignment, isSet ? 'justify' : 'left');
    }
});

test('the margin of a page with little but a list is that of the other pages', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    let y = 80;
    while (y < 700) y = first.paragraph(y, BODY, { right: RIGHT, justify: true });
    second.text(72, 80, 'Teslim eden kişi: Kemal Durukan');
    for (let i = 0; i < 5; i++) second.text(90, 110 + i * 18, `${i + 1}.`).text(108, 110 + i * 18, `Belge örneği ve eki olan kayıt ${'abcde'[i]}`);
    // Wrapped as far from the right as the list starts from the left
    second.paragraph(200, `f) ${BODY}`, { left: 90, right: 505 });
    second.text(90, 280, 'Gereğini saygılarımla arz ederim.');
    const parsed = await convert(first, second);
    assert.equal(find(parsed, 'Teslim eden').firstLineIndent || 0, 0);
    assert.equal(find(parsed, '1.').leftIndent, 18);
    assert.equal(find(parsed, 'Gereğini').leftIndent, 18);
});

test('right-aligned lines in a font with wide spaces show the margin, and stay right-aligned', async () => {
    const page = new PdfPage();
    // As Courier has: letters and spaces 0.6 of the size wide
    const mono = `<< /Type /Font /Subtype /Type1 /BaseFont /Courier /FirstChar 1 /LastChar 255 /Widths [${'600 '.repeat(255)}] /Encoding /WinAnsiEncoding >>`;
    const rows = ['Saat ondörtte ambarda bulunan mallar tek tek sayılmıştır, eksik', 'olan kalemler listede gösterilmiş ve bu tutanak düzenlenerek üç', 'nüsha hâlinde imza altına alınmıştır, birer nüshası taraflara', 'verilmiş olup asıl nüsha dosyada saklanacaktır.'];
    const text = value => value.replace(/[ıİşŞğĞ]/g, 'i');
    rows.forEach((row, i) => page.text(72, 80 + i * 14, text(row), { font: 'M', size: 12 }));
    // Right before where the first word of a next line would still have fitted
    const right = Math.min(...rows.slice(1).map((row, i) => 72 + (rows[i].length + 1 + row.split(' ')[0].length) * 7.2)) - 1;
    for (const [i, name] of ['Tutanak yazan', 'Ad Soyad'].entries()) page.text(right - name.length * 7.2, 160 + i * 14, name, { font: 'M', size: 12 });
    const { parsed } = await convertPdf(buildPdf([page], { fonts: { M: mono } }));
    assert.deepEqual(['Tutanak', 'Ad Soyad'].map(start => find(parsed, start).alignment), ['right', 'right']);
});

// ---- Lines drawn under text --------------------------------------------------------------------

test('a value of several words on dots or underscores leaves none of them between its words', async () => {
    const page = new PdfPage();
    page.text(72, 80, `Bedeli ${'.'.repeat(60)}`).text(155.5, 80, '4 500 TL');
    page.text(72, 104, `Adresi ${'.'.repeat(60)}`).text(155.5, 104, 'Örnek Mah. 14. Sok. No 3');
    page.text(72, 128, `Tarih ${'_'.repeat(50)}`).text(155.5, 128, '7 Mayıs 2025');
    page.text(72, 152, `İlk ${'.'.repeat(20)}`).text(110, 152, 'Bir').text(260, 152, `son ${'.'.repeat(20)}`).text(300, 152, 'İki');
    const own = written(await convert(page));
    const [amount, address, date, two] = own.map(textOf);
    assert.match(amount, /^Bedeli \.+ ?4 500 TL ?\.+$/);
    assert.match(address, /^Adresi \.+ ?Örnek Mah\. 14\. Sok\. No 3 ?\.+$/);
    assert.match(date, /^Tarih _+ ?7 Mayıs 2025 ?_+$/);
    assert.match(two, /^İlk \.+ ?Bir ?\.+.*son \.+ ?İki ?\.+$/);
    assert.equal(Array.from(own[2].runs).filter(run => run.underline).map(run => run.text).join(''), '7 Mayıs 2025');
});

test('the border under a line with a text at each end doesn\'t underline them, a line drawn as an underline does', async () => {
    const page = new PdfPage();
    page.text(72, 80, 'Dosya No: 2024/7').right(RIGHT, 80, 'Celse: 12.05.2024').line(72, 84, RIGHT, 84);
    page.text(72, 110, 'Dosya No: 2023/9').right(RIGHT, 110, 'Celse: 11.04.2024').line(72, 111.4, RIGHT, 111.4);
    page.paragraph(140, `${BODY} ${BODY}`, { right: RIGHT, justify: true });
    const result = await convertPdf(buildPdf([page]));
    const isUnderlined = start => Array.from(find(result.parsed, start).runs).some(run => run.underline);
    assert.deepEqual(['Dosya No: 2024', 'Dosya No: 2023'].map(isUnderlined), [false, true]);
    assert.ok(result.codes.includes('pdfDrawings'));
});

test('a line under the heading of a column is no blank after it, a name on a line after a label still is', async () => {
    const page = new PdfPage();
    const columns = [[72, 280], [315, 523]];
    columns.forEach(([left, right], i) => {
        page.paragraph(80 - i * 2, BODY, { left, right, justify: true });
        page.text(left, 250 - i * 2, 'Hesaplama Yöntemi', { font: 'B', size: 13 }).line(left, 254 - i * 2, right, 254 - i * 2);
        page.paragraph(272 - i * 2, BODY, { left, right, justify: true });
    });
    const parsed = await convert(page);
    assert.equal(texts(parsed).filter(text => text === 'Hesaplama Yöntemi').length, 2);
    assert.ok(!texts(parsed).some(text => text.includes('_')));
    const form = new PdfPage();
    form.text(72, 80, 'Ad Soyad:').text(130, 80, 'Kemal Durukan', { font: 'B' }).line(130, 82, 400, 82);
    assert.match(texts(await convert(form))[0], /^Ad Soyad: *Kemal Durukan *_+$/);
});

test('a column goes on where its text starts further out than the list beside the other column', async () => {
    const page = new PdfPage();
    let y = 80;
    for (let i = 1; i <= 9; i++) y = page.paragraph(y, `${i}) ${BODY.split(' ').slice(i, i + 9).join(' ')}.`, { left: 85, right: 280, leading: 13.8 });
    y = page.paragraph(y + 5, `Kalan ${BODY}`, { left: 72, right: 280, leading: 13.8 });
    page.paragraph(y + 5, `Sonra ${BODY}`, { left: 72, right: 280, leading: 13.8 });
    page.paragraph(80, `Sağdaki ${BODY}`, { left: 315, right: 523, leading: 13.8 });
    const starts = texts(await convert(page)).map(text => text.split(' ')[0]);
    assert.deepEqual(starts, ['1)', '2)', '3)', '4)', '5)', '6)', '7)', '8)', '9)', 'Kalan', 'Sonra', 'Sağdaki']);
});

test('a heading in the first column ends no columns where the next number already stands in the second', async () => {
    const page = new PdfPage();
    const [first, second] = [{ left: 72, right: 280, leading: 14 }, { left: 315, right: 523, leading: 14 }];
    const wrapped = `${BODY} Taraflar bunu kabul etmiştir.`;
    const left = page.paragraph(80, `Önce ${wrapped}`, first);
    const right = new PdfPage().paragraph(98, `Sağda ${wrapped}`, second);
    // Both columns have a gap at one height by chance. (Each is drawn to its foot, as programs do)
    const y = Math.max(left, right) + 30;
    page.text(72, y - 4, '2. Hesaplama', { font: 'B' });
    page.paragraph(y + 22, `Kalan ${wrapped}`, first);
    page.text(315, 80, '3. Tebligat', { font: 'B' }).paragraph(98, `Sağda ${wrapped}`, second);
    page.paragraph(y + 22, `Sonra ${wrapped}`, second);
    const starts = texts(await convert(page)).map(text => text.split(/\s/).slice(0, 2).join(' '));
    assert.deepEqual(starts.map(text => text.replace(/^(\D\S+) .*/, '$1')), ['Önce', '2. Hesaplama', 'Kalan', '3. Tebligat', 'Sağda', 'Sonra']);
});

// ---- Labels and tables of few lines -------------------------------------------------------------

/** Each table's rows with the text of their cells */
const tablesIn = parsed => Array.from(parsed.elements).filter(element => element.type === 'table')
    .map(table => Array.from(table.rows, row => Array.from(row.cells, cell => Array.from(cell.paragraphs || cell.elements).map(textOf).join(' / ').trim())));

test('a label that wrapped in its column stays one label, wherever its value stands', async () => {
    const page = new PdfPage();
    const [x, start] = [72, 172];
    const field = (y, label, value) => page.text(x, y, label).text(start, y, value);
    field(80, 'Alacaklı', ': Belgin Sarıtaş');
    // Its value beside its last line, in the middle and beside its first
    page.text(x, 102, 'Borçlunun açık');
    field(116, 'adresi', ': Papatya Cad. No 19 Göktepe');
    page.text(x, 138, 'İşyeri olarak').text(start, 145, ': Işıklar Cad. No 7 Göktepe').text(x, 152, 'kullanılan yer');
    field(174, 'Vergi No', ': 1234567890');
    field(196, 'Talebin özeti', ': Aidat borcunun kapatılmaması nedeniyle açılan takibe yapılan itirazın');
    field(210, 'ile konusu', 'iptali ile takibin devamı, icra inkâr tazminatı ve yargılama giderleri');
    field(232, 'Tarih', ': 12.05.2024');
    page.paragraph(270, BODY, { right: RIGHT });
    assert.deepEqual(texts(await convert(page)).slice(0, -1).map(text => text.replace(/ ?→ ?/, '→')), [
        'Alacaklı→: Belgin Sarıtaş', 'Borçlunun açık adresi→: Papatya Cad. No 19 Göktepe', 'İşyeri olarak kullanılan yer→: Işıklar Cad. No 7 Göktepe',
        'Vergi No→: 1234567890',
        'Talebin özeti ile konusu→: Aidat borcunun kapatılmaması nedeniyle açılan takibe yapılan itirazın iptali ile takibin devamı, icra inkâr tazminatı ve yargılama giderleri',
        'Tarih→: 12.05.2024'
    ]);
});

test('labels under each other that are entries of their own aren\'t joined', async () => {
    const page = new PdfPage();
    const rows = [['Borçlunun açık', ': Kemal Durukan'], ['Adresi', ': Papatya Cad. No 19'], ['Vergi No', ': 1234567890'], ['Konusu', ': Kira alacağı']];
    rows.forEach(([label, value], i) => page.text(72, 80 + i * 14, label).text(150, 80 + i * 14, value));
    assert.equal(texts(await convert(page)).length, 4);
});

test('a label left empty in a form is not the end of the one above it', async () => {
    const forms = [
        [['HACİZ İSTEYEN', ': Kemal Durukan'], ['VEKİLİ'], ['BORÇLU ŞİRKET', ': Örnek Yapı A.Ş.'], ['VEKİLİ', ': Av. Selin Aras'], ['ADRESİ', ': Örnek Mah.']],
        [['DAVACILAR'], ['KEMAL DURUKAN', ': 1. Sokak'], ['SELİN ARAS', ': 2. Sokak'], ['DAVALILAR'], ['ÖRNEK YAPI', ': 3. Sokak'], ['DENEME GIDA', ': 4. Sokak']]
    ];
    for (const rows of forms) {
        const page = new PdfPage();
        rows.forEach(([label, value], i) => {
            page.text(72, 80 + i * 18, label, { font: 'B' });
            if (value) page.text(165, 80 + i * 18, value);
        });
        page.paragraph(230, BODY, { right: RIGHT });
        assert.deepEqual(texts(await convert(page)).slice(0, -1).map(text => text.replace(/ ?→ ?/, '→')), rows.map(row => row.join('→')));
    }
    // One that can't stand by itself is
    const page = new PdfPage();
    const rows = [['BORÇLUNUN', ': Örnek Mah. 3'], ['ADRESİ'], ['KONUSU', ': Alacak'], ['TARİHİ', ': 1.2.2024'], ['SAYISI', ': 12']];
    rows.forEach(([label, value], i) => {
        page.text(72, 80 + i * 14, label, { font: 'B' });
        if (value) page.text(140, 80 + i * 14, value);
    });
    assert.match(texts(await convert(page))[0], /^BORÇLUNUN ADRESİ ?→: Örnek Mah\. 3$/);
});

test('rows of a table with lines around its heading are told by a little room between them', async () => {
    const page = new PdfPage();
    page.line(72, 80, RIGHT, 80).line(72, 100, RIGHT, 100);
    page.text(78, 94, 'Başlık', { font: 'B' }).text(190, 94, 'Açıklama', { font: 'B' });
    const rows = [['Devir Yasağı'], ['Kişisel Verilerin', 'Korunması'], ['Yıllık İzin'], ['Uyuşmazlığın', 'Çözümü']];
    const value = ['Taraflar bu sözleşmeden doğan haklarını karşı tarafın', 'onayı olmadan başkasına devredemez ve bu yasağa', 'aykırı davranan taraf doğan zararı karşılar.'];
    let y = 115;
    for (const label of rows) {
        label.forEach((text, i) => page.text(78, y + i * 14.4, text));
        value.forEach((text, i) => page.text(190, y + i * 14.4, text));
        y += 2 * 14.4 + 17.6;
    }
    page.line(72, y - 10, RIGHT, y - 10);
    const [table] = tablesIn(await convert(page));
    assert.deepEqual(table.map(row => row[0]), ['Başlık', 'Devir Yasağı', 'Kişisel Verilerin Korunması', 'Yıllık İzin', 'Uyuşmazlığın Çözümü']);
    assert.deepEqual(table.slice(1).map(row => row[1].replace(' / ', ' ')), rows.map(() => value.join(' ')));
});

const CLAIMS = [
    ['Davacı taşınmazın teslim edildiğini', 've bedelin iki aydır ödenmediğini,', 'sözleşmeyi feshettiğini söylemiştir.'],
    ['Davalı bedelin elden ödendiğini ve', 'belgenin verilmediğini bildirmiştir.']
];
/** Two cells side by side, each with lines of its own; returns the last line's baseline */
function claims(page, y) {
    CLAIMS.forEach((lines, k) => lines.forEach((text, i) => page.text([78, 304][k], y + i * 14, text)));
    return y + 28;
}

test('a table with a line under each row only has its heading and its last row, one row included', async () => {
    for (const count of [1, 3]) {
        const page = new PdfPage();
        let y = page.paragraph(80, BODY, { right: RIGHT });
        page.text(170, y + 14, 'İddia', { font: 'B' }).text(395, y + 14, 'Yanıt', { font: 'B' });
        y += 20;
        page.line(72, y, RIGHT, y);
        for (let i = 0; i < count; i++) {
            y = claims(page, y + 15) + 6;
            page.line(72, y, RIGHT, y);
        }
        page.paragraph(y + 20, BODY, { right: RIGHT });
        const parsed = await convert(page);
        const [table] = tablesIn(parsed);
        assert.ok(table, `${count} rows`);
        assert.deepEqual(table[0], ['İddia', 'Yanıt']);
        assert.equal(table.length, count + 1);
        assert.ok(table.slice(1).every(([a, b]) => a === CLAIMS[0].join(' ') && b === CLAIMS[1].join(' ')));
        assert.equal(written(parsed).length, 2);
    }
});

test('a table that has only its heading and a row at the foot of a page is one with the rest', async () => {
    const xs = [72, 180, 340, RIGHT];
    const row = (page, y, cells, options) => cells.forEach((text, i) => page.text(xs[i] + 8, y, text, options));
    const values = i => [`${i}.`, `0${i}.02.2024`, `${i}75,83 TL`];
    for (const style of ['lines', 'shaded']) {
        const [first, second] = [new PdfPage(), new PdfPage()];
        const heading = (page, y) => {
            if (style === 'lines') page.line(72, y, RIGHT, y).line(72, y + 20, RIGHT, y + 20);
            else xs.slice(1).forEach((x, i) => page.fill(xs[i], y, x, y + 20, '0.85 0.85 0.85'));
            row(page, y + 14, ['Taksit', 'Vade', 'Tutar'], { font: 'B' });
        };
        let y = 80;
        while (y < 660) y = first.paragraph(y, BODY, { right: RIGHT }) + 6;
        heading(first, 720);
        row(first, 754, values(1));
        heading(second, 72);
        for (let i = 2; i < 9; i++) {
            if (style === 'shaded' && i % 2 === 0) xs.slice(1).forEach((x, k) => second.fill(xs[k], 92 + (i - 2) * 20, x, 112 + (i - 2) * 20, '0.95 0.95 0.95'));
            row(second, 106 + (i - 2) * 20, values(i));
        }
        if (style === 'lines') second.line(72, 232, RIGHT, 232);
        second.paragraph(270, BODY, { right: RIGHT });
        const parsed = await convert(first, second);
        const tables = tablesIn(parsed);
        assert.equal(tables.length, 1, style);
        assert.deepEqual(tables[0].map(([cell]) => cell), ['Taksit', '1.', '2.', '3.', '4.', '5.', '6.', '7.', '8.'], style);
        assert.ok(!texts(parsed).some(text => /_|Taksit/.test(text)), style);
    }
});

test('rows shaded in turn stay rows, however few lines the shaded ones have, and the last keeps all its lines', async () => {
    const page = new PdfPage();
    const shade = (from, to, gray) => page.fill(72, from, 298, to, gray).fill(298, from, RIGHT, to, gray);
    const [dark, light] = ['0.85 0.85 0.85', '0.95 0.95 0.95'];
    let y = page.paragraph(80, BODY, { right: RIGHT });
    shade(y, y + 19, dark);
    page.text(78, y + 13, 'İddia', { font: 'B' }).text(304, y + 13, 'Yanıt', { font: 'B' });
    y = claims(page, claims(page, y + 34) + 14) + 5;
    shade(y, y + 19, light);
    page.text(78, y + 13, 'Belge sunulmamıştır.').text(304, y + 13, 'Belge ektedir.');
    y = claims(page, y + 34) + 5;
    shade(y, y + 19, light);
    page.text(78, y + 13, 'Tanık dinlenmelidir.').text(304, y + 13, 'Tanık yoktur.');
    y = claims(page, y + 34);
    page.paragraph(y + 26, BODY, { right: RIGHT });
    const parsed = await convert(page);
    const [table] = tablesIn(parsed);
    const claim = [CLAIMS[0].join(' '), CLAIMS[1].join(' ')];
    const twice = claim.map(text => `${text} ${text}`);
    assert.deepEqual(table.map(row => row.map(text => text.replace(/[\s/]+/g, ' '))), [['İddia', 'Yanıt'], twice, ['Belge sunulmamıştır.', 'Belge ektedir.'], claim, ['Tanık dinlenmelidir.', 'Tanık yoktur.'], claim]);
    assert.equal(written(parsed).length, 2);
});

test('rows whose steps differ a little by rounding stay rows of their own', async () => {
    const page = new PdfPage();
    const names = ['Ada Örnek', 'Efe Deneme', 'Su Örnek', 'Can Deneme', 'Ece Örnek', 'Ali Deneme', 'Oya Örnek'];
    page.line(72, 88, 523, 88).line(72, 110, 523, 110);
    page.text(78, 102, 'Sıra', { font: 'B' }).text(130, 102, 'Ad', { font: 'B' }).text(330, 102, 'Görev', { font: 'B' });
    let y = 124;
    names.forEach((name, i) => {
        page.text(78, y, String(i + 1)).text(130, y, name).text(330, y, i % 2 > 0 ? 'Üye' : 'Başkan');
        y += i % 2 > 0 ? 20.1 : 18.2;
    });
    page.line(72, y - 10, 523, y - 10);
    const [table] = tablesIn(await convert(page));
    assert.deepEqual(table.slice(1).map(row => row[1]), names);
});

test('a row without a color under a heading that a page repeats keeps all its lines', async () => {
    const page = new PdfPage();
    const shade = (y, gray) => page.fill(72, y, 298, y + 14, gray).fill(298, y, RIGHT, y + 14, gray);
    const heading = y => {
        shade(y, '0.85 0.85 0.85');
        page.text(160, y + 11, 'İddia', { font: 'B' }).text(390, y + 11, 'Yanıt', { font: 'B' });
    };
    page.paragraph(80, BODY, { right: RIGHT });
    heading(660);
    page.fill(72, 674, 298, 720, '0.95 0.95 0.95').fill(298, 674, RIGHT, 720, '0.95 0.95 0.95');
    claims(page, 687);
    const next = new PdfPage();
    next.fill(72, 72, 298, 86, '0.85 0.85 0.85').fill(298, 72, RIGHT, 86, '0.85 0.85 0.85');
    next.text(160, 83, 'İddia', { font: 'B' }).text(390, 83, 'Yanıt', { font: 'B' });
    const y = claims(next, 98);
    next.paragraph(y + 40, BODY, { right: RIGHT });
    const tables = tablesIn(await convert(page, next));
    const claim = [CLAIMS[0].join(' '), CLAIMS[1].join(' ')];
    assert.deepEqual(tables, [[['İddia', 'Yanıt'], claim, claim]]);
});

test('sentences that end on the same line in both columns begin no row where the next word had no room', async () => {
    const page = new PdfPage();
    const rows = [
        ['Davacı kira bedelinin iki aydır davalıca ödenmediğini belirtti. Taşınmazın boş teslimini ve giderlerin davalıdan alınmasını istemiştir.',
            'Davalı bedelin tamamını elden ve zamanında ödediğini bildirdi. Tanıkların dinlenmesini ve davanın bütünüyle reddini istemiştir.'],
        ['Onarım giderleri sözleşmeye göre davacıya aittir ve fatura dosyaya sunulmuştur.', 'Giderlere ilişkin hiçbir belge yoktur ve fatura davalıya gönderilmemiştir.'],
        ['Depozito iade edilmemiş ve borca sayıldığı da bildirilmemiştir.', 'Depozito son iki ayın kirasına ve ortak giderlere sayılmıştır.']
    ];
    const wrap = text => text.split(' ').reduce((lines, word) => {
        const line = [...lines.slice(-1), word].join(' ');
        return lines.length > 0 && widthOf(line, 12) <= 210 ? [...lines.slice(0, -1), line] : [...lines, word];
    }, []);
    // Both first sentences end with a line, and the next word had no room there
    assert.ok(rows[0].every(text => wrap(text)[1].endsWith('.')), rows[0].map(wrap).join(' | '));
    page.line(72, 88, 523, 88).line(72, 104, 523, 104);
    page.text(160, 100, 'İddia', { font: 'B' }).text(390, 100, 'Yanıt', { font: 'B' });
    let y = 116;
    for (const row of [...rows, ...rows]) {
        row.forEach((text, k) => wrap(text).forEach((line, i) => page.text([78, 304][k], y + i * 14, line)));
        y += Math.max(...row.map(text => wrap(text).length)) * 14;
    }
    page.line(72, y - 9, 523, y - 9);
    const [table] = tablesIn(await convert(page));
    assert.deepEqual(table.slice(1), [...rows, ...rows]);
});

test('an underlined heading keeps its underline over a table at the foot of a page and beside another column', async () => {
    const page = new PdfPage();
    const underlined = parsed => parsed.elements.filter(element => element.type === 'paragraph').flatMap(({ runs }) => runs.filter(run => run.underline).map(run => run.text)).join(' ');
    const heading = (target, y) => target.line(72, y - 11, 523, y - 11).line(72, y + 4, 523, y + 4).text(78, y, 'Başlık', { font: 'B' }).text(304, y, 'Değerlendirme', { font: 'B' });
    page.paragraph(80, BODY, { right: RIGHT });
    page.text(72, 684, 'Hesaplama', { font: 'B' }).line(72, 686, 72 + widthOf('Hesaplama', 12), 686);
    page.line(72, 695, 523, 695).text(78, 706, 'Başlık', { font: 'B' }).text(304, 706, 'Değerlendirme', { font: 'B' }).text(78, 722, 'Kira').text(304, 722, 'Bedelin ödendiği anlaşılmıştır.');
    const next = new PdfPage();
    heading(next, 83).text(78, 99, 'Aidat').text(304, 99, 'Belge sunulmamıştır.').text(78, 115, 'Gider').text(304, 115, 'Fatura ektedir.').line(72, 103, 523, 103).line(72, 120, 523, 120);
    next.paragraph(160, BODY, { right: RIGHT });
    assert.equal(underlined(await convert(page, next)), 'Hesaplama');

    // Its baseline is a little over that of the line in the other column, and a rule is drawn under both
    const columns = new PdfPage();
    const text = ['Müvekkil kira bedelini her ay', 'zamanında ödemiş ve bunun', 'belgelerini de saklamıştır ve', 'davalı bunları görmüştür ama', 'yine de ihtarname göndermiş', 've tahliye istemiştir, oysa', 'sözleşme sürmektedir ve bir', 'aykırılık bulunmamaktadır.'];
    text.forEach((line, i) => columns.text(72, 80 + i * 15, line).text(310, i < 3 ? 80 + i * 15 : 108 + i * 15, line));
    const y = 80 + 3 * 15 - 3.8;
    columns.text(310, y, 'Ödeme', { font: 'B', size: 14 });
    columns.line(310, y + 1, 310 + widthOf('Ödeme', 14), y + 1, 0.5).line(310, y + 4, 310 + widthOf(text[4], 12), y + 4, 0.5);
    assert.equal(underlined(await convert(columns)), 'Ödeme');
});
