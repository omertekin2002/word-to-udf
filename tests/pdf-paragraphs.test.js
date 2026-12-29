const { test } = require('node:test');
const assert = require('node:assert/strict');
const { assertOffsetsInBounds, loadConverter } = require('./helpers');
const { PdfPage, buildPdf, convertPdf, widthOf } = require('./helpers/pdf');

// Where paragraphs of a PDF begin and end, and how they are aligned, indented and spaced. A PDF only
// has lines at positions, so each test sets lines the way word processors and browsers do.

const WORDS = ('davalı şirketin sunduğu belgeler incelenmiş ve sözleşmenin feshine ilişkin ihtarnamenin süresinde ' +
    'gönderilmediği anlaşılmış olup bu nedenle alacağın tahsili istemiyle iş mahkemesinde dava açılması gerekmiştir').split(' ');
/** A sentence of some words, that starts with a word of its own */
const prose = (start, count, from = 0) => `${start} ${Array.from({ length: count }, (_, i) => WORDS[(from + i) % WORDS.length]).join(' ')}.`;

const textOf = paragraph => paragraph.runs.map(run => (run.type === 'tab' ? '→' : run.type === 'image' ? '[image]' : run.text)).join('');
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

/** Lines at their places: [x, text] or [x, text, options], `leading` apart */
function lines(page, y, leading, rows, options = {}) {
    rows.forEach(([x, text, own], i) => page.text(x, y + i * leading, text, { ...options, ...own }));
    return y + rows.length * leading;
}

/** A line with its spaces stretched to the right margin, as justified text is */
function justified(page, x, y, text, right = 523) {
    return page.text(x, y, text, { wordSpacing: (right - x - widthOf(text, 12)) / (text.split(' ').length - 1) });
}

/** Lines from one place to another, as the program that drew them set their words: [x0, x1, y, text] */
function placed(page, rows, options = {}) {
    const size = options.size || 12;
    for (const [x0, x1, y, text] of rows) page.text(x0, y, text, { ...options, wordSpacing: (x1 - x0 - widthOf(text, size)) / Math.max(1, text.split(' ').length - 1) });
    return page;
}

test('a justified paragraph ends at a line that stops short of the margin, however little room is left', async () => {
    const page = new PdfPage();
    let y = page.paragraph(80, prose('Birinci', 40), { justify: true, right: 523 });
    justified(page, 72, y, 'Sözleşmenin feshi hakkında taraflar arasında yapılan görüşmelerden');
    const last = 'sonuç alınamadığından davalı şirkete noter aracılığıyla ihtar gönderildi bile';
    assert.ok(widthOf(last, 12) > 380 && widthOf(last, 12) < 445);
    page.text(72, y + 18, last);
    page.paragraph(y + 36, prose('Uyuşmazlıklarınçözümündeyetkili', 40), { justify: true, right: 523 });
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed).map(text => text.split(' ')[0]), ['Birinci', 'Sözleşmenin', 'Uyuşmazlıklarınçözümündeyetkili']);
    assert.ok(written(parsed).every(paragraph => paragraph.alignment === 'justify'));
});

test('a bold heading under a full line, and space no line of the text has, start a paragraph', async () => {
    const page = new PdfPage();
    const full = 'sözleşme gereğince ödenmesi gereken bedelin tamamı davalıdan istenmiştir şimdi';
    lines(page, 80, 14, [[72, 'Dava konusu bedelin ödenmemesi üzerine davalıya ihtar çekilmiş olup sonuçta bu'], [72, full], [72, 'DELİLLER VE HUKUKİ NEDENLER', { font: 'B' }]]);
    lines(page, 130, 14, [[72, 'Bilirkişi incelemesi yapılması istenmiş ve verilen ara karar gereğince alınan'], [72, `${full}.`]]);
    lines(page, 161, 14, [[72, 'Uyuşmazlığınçözümüne ilişkin tanıkların dinlenmesi talebimiz kabul edilmiş olup'], [72, 'dosya karara çıkmıştır.']]);
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed).map(text => text.split(' ')[0]), ['Dava', 'DELİLLER', 'Bilirkişi', 'Uyuşmazlığınçözümüne']);
});

test('a line whose last column stands at the right margin is complete', async () => {
    const page = new PdfPage();
    page.text(72, 80, 'Dosya No: 2024/123').right(523, 80, '01.01.2024');
    page.text(72, 98, 'Asıl alacak').right(523, 98, '10.000,00 TL').text(72, 116, 'Toplam').right(523, 116, '11.250,00 TL');
    let y = page.paragraph(134, prose('Metin', 40), { justify: true, right: 523 });
    // Labels whose value fills its line, and one whose value wraps to its own column
    const value = ': Örnek Sanayi ve Ticaret Anonim Şirketi, Örnek Mah. No 55 K. 12';
    page.text(72, y + 20, 'DAVACI').text(523 - widthOf(value, 12), y + 20, value);
    page.text(72, y + 38, 'DAVALI').text(523 - widthOf(value, 12), y + 38, ': Ad Soyad');
    page.text(72, y + 56, 'ADRES').text(172, y + 56, 'Örnek Mahallesi Örnek Caddesi Örnek Apartmanı B Blok Kat 12 Daire')
        .text(172, y + 74, 'Yirmidört Örnekşehir');
    const parsed = await convert(page);
    const [file, claim, total, , plaintiff, defendant, address] = texts(parsed);
    assert.deepEqual([file, claim, total], ['Dosya No: 2024/123→01.01.2024', 'Asıl alacak→10.000,00 TL', 'Toplam→11.250,00 TL']);
    assert.deepEqual([plaintiff, defendant], [`DAVACI→${value}`, 'DAVALI→: Ad Soyad']);
    assert.match(address, /^ADRES→.*Daire Yirmidört Örnekşehir$/);
});

test('a contents list keeps its lines, with the page number at a tab with dots', async () => {
    const page = new PdfPage();
    const entry = (y, x, text, number) => {
        const from = Math.ceil((x + widthOf(`${text} `, 12)) / 6) * 6;
        page.text(x, y, text).text(from, y, '.'.repeat(Math.floor((523 - widthOf(number, 12) - from) / 6))).right(523, y, number);
    };
    entry(80, 72, 'Amaç', '10');
    entry(98, 72, 'Kapsam', '13');
    page.text(72, 116, 'Personelin görevde yükselme ve unvan değişikliği sınavlarına ilişkin hükümlerle');
    entry(134, 72, 'başvuru şartları', '123');
    page.text(72, 170, 'Tutar: ............................ TL olarak yazılır.');
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed), ['Amaç→10', 'Kapsam→13',
        'Personelin görevde yükselme ve unvan değişikliği sınavlarına ilişkin hükümlerle başvuru şartları→123',
        'Tutar: ............................ TL olarak yazılır.']);
    const [{ position, alignment, leader }] = find(parsed, 'Amaç').tabStops;
    assert.deepEqual([Math.round(position), alignment, leader], [451, 2, 1]);
});

for (const justify of [true, false]) {
    test(`text set in from both margins stays whole and keeps both indents, ${justify ? 'justified' : 'ragged'}`, async () => {
        const page = new PdfPage();
        let y = page.paragraph(80, prose('Önce', 45), { justify, right: 523 });
        y = page.paragraph(y, prose('Alıntı', 60, 3), { justify, left: 108, right: 487 });
        page.paragraph(y, prose('Sonra', 45, 5), { justify, right: 523 });
        const parsed = await convert(page);
        assert.deepEqual(texts(parsed), [prose('Önce', 45), prose('Alıntı', 60, 3), prose('Sonra', 45, 5)]);
        const [alignment, left, , right] = layoutOf(find(parsed, 'Alıntı'));
        assert.deepEqual([alignment, left], [justify ? 'justify' : 'left', 36]);
        assert.ok(Math.abs(right - 36) <= 5, `right indent ${right}`);
        assert.deepEqual(layoutOf(find(parsed, 'Sonra')).slice(1), [0, 0, 0]);
    });
}

test('one wide line, as a letterhead has, does not set the margin the text wraps at', async () => {
    const page = new PdfPage();
    page.text(40, 60, 'ÖRNEK HUKUK BÜROSU Örnek Mahallesi Örnek Caddesi No 5 Merkez Tel 000 000 00 00 ornek@ornek.example');
    let y = 110;
    for (const start of ['Bir', 'İki', 'Üç']) y = page.paragraph(y, prose(start, 45, start.length * 3), { left: 85, right: 510 });
    assert.equal(texts(await convert(page)).length, 4);
});

test('short paragraphs of one line stay apart where nothing shows the right margin', async () => {
    const page = new PdfPage();
    const sentences = ['Davalı şirket yetkilisi Ad Soyad duruşmaya katılmamıştır dün.', 'Müvekkil şirket temsilcisi hazır bulunmuş ve beyanda durmuş.',
        'Tanık olarak bildirilen kişiler dinlenmek üzere çağrılmıştı.', 'Bilirkişi raporu dosyaya sunulmuş ve taraflara verilmiştir.',
        'Keşif yapılmasına gerek olup olmadığı ayrıca tartışılmıştır.', 'Sonraki duruşma günü taraflara usulünce tebliğ edilecektir.'];
    lines(page, 80, 14, sentences.map(text => [72, text]));
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed), sentences);
    assert.ok(parsed.pageSetup.rightMargin < 80, `right margin ${parsed.pageSetup.rightMargin}`);
});

test('a paragraph whose first line hangs out is whole, whatever it starts with', async () => {
    const page = new PdfPage();
    let y = page.paragraph(80, prose('Yazar,', 45), { hanging: 36, justify: true, right: 523 });
    y = page.paragraph(y, prose('MADDE 12 -', 45, 4), { hanging: 36, justify: true, right: 523 });
    page.paragraph(y, prose('1.10.1.', 45, 8), { hanging: 21, justify: true, right: 523 });
    const parsed = await convert(page);
    assert.deepEqual(written(parsed).map(layoutOf), [['justify', 36, -36, 0], ['justify', 36, -36, 0], ['justify', 21, -21, 0]]);
});

test('a wrapped line that starts with a number, an amount or an abbreviation is not a list item', async () => {
    const page = new PdfPage();
    const first = '1. Karar taraflarca süresinde istinaf edilmiş ve dosya Yargıtay ilgili birimi olan';
    justified(page, 72, 80, first);
    page.text(72, 98, '12. Hukuk Dairesine gönderilmiştir.');
    justified(page, 72, 116, '2. Davalı tarafın sözleşme uyarınca ödemesi gereken bedelin toplamı olan');
    page.text(72, 134, '1.250.000 TL ödenmemiştir.');
    justified(page, 72, 152, '3. Somut olaya uygulanması gereken hüküm ise 6100 sayılı Kanunun açıkça belirtilen');
    page.text(72, 170, '4. maddesi olup bu açıktır.');
    justified(page, 72, 188, '4. Bu maddenin tek satırı ise bu satırı tam olarak kenarına kadar dolduracak uzunluktadır.');
    page.text(72, 206, '5. Son madde kısadır.');
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed).map(text => text.slice(0, 2)), ['1.', '2.', '3.', '4.', '5.']);
    assert.match(texts(parsed)[2], /belirtilen 4\. maddesi olup/);
});

test('words tied to the next by a non-breaking space or an abbreviation go to the next line together', async () => {
    const page = new PdfPage();
    lines(page, 80, 14, [
        [72, 'Uyuşmazlıkta uygulanması gereken kural 6100 sayılı Kanunun'], [72, '5.\u00A0maddesininbirincifıkrasında yazılıdır ve bu fıkra uyarınca mahkeme bunun üzerine'],
        [72, 'davanın kabulüne karar vermelidir çünkü sözleşmeyi davacı vekili'], [72, 'Av. Örnekgillerdenbirkişi incelemiştir ve davalı buna karşı bir belge sunmamıştır'], [72, 'hiçbir zaman.']]);
    assert.equal(texts(await convert(page)).length, 1);
});

test('pages with margins of their own are measured on their own, and written from the same margin', async () => {
    const wide = new PdfPage();
    const narrow = new PdfPage();
    for (const [page, left, right] of [[wide, 72, 523], [narrow, 110, 480]]) {
        let y = 80;
        for (const start of ['Bir', 'İki', 'Üç', 'Dört']) y = page.paragraph(y, prose(start, 48, start.length * 2), { left, right, justify: true });
    }
    const parsed = await convert(wide, narrow);
    assert.equal(written(parsed).length, 8);
    assert.ok(written(parsed).every(paragraph => layoutOf(paragraph).join() === 'justify,0,0,0'));
});

test('a paragraph keeps its own line spacing next to text with another, up to three lines', async () => {
    const page = new PdfPage();
    let y = 80;
    for (const start of ['Bir', 'İki', 'Üç']) y = page.paragraph(y, prose(start, 45, start.length * 2), { justify: true, right: 523, leading: 14 });
    y = page.paragraph(y + 10, prose('Aralıklı', 45), { justify: true, right: 523, leading: 21 });
    page.paragraph(y + 20, prose('Seyrek', 45, 6), { justify: true, right: 523, leading: 41.4 });
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed).map(text => text.split(' ')[0]), ['Bir', 'İki', 'Üç', 'Aralıklı', 'Seyrek']);
    assert.deepEqual([find(parsed, 'Aralıklı').lineSpacing, find(parsed, 'Seyrek').lineSpacing], [1.5, 3]);
});

test('a frame with room inside holds one paragraph, and a frame round the page is no table', async () => {
    const page = new PdfPage();
    page.table([72, 523], [100, 260], [[]]);
    page.paragraph(130, prose('Çerçeveli', 45), { left: 110, right: 485, justify: true });
    const box = (await convert(page)).elements.find(element => element.type === 'table').rows[0].cells[0];
    assert.deepEqual(Array.from(box.paragraphs, textOf), [prose('Çerçeveli', 45)]);
    assert.equal(box.paragraphs[0].alignment, 'justify');
    assert.ok(box.paragraphs[0].leftIndent > 25 && box.paragraphs[0].rightIndent > 25);

    const framed = new PdfPage();
    framed.table([40, 555], [40, 75, 800], [[]]);
    framed.centered(62, 'ÖRNEK BAŞLIK', { font: 'B' });
    framed.paragraph(110, prose('Metin', 45), { justify: true, right: 523 });
    const parsed = await convert(framed);
    assert.ok(parsed.elements.every(element => element.type === 'paragraph'));
    assert.deepEqual(texts(parsed), ['ÖRNEK BAŞLIK', prose('Metin', 45)]);
    assert.ok(parsed.findings.some(({ code }) => code === 'pdfDrawings'));
});

test('a title over a wide table does not set the margins', async () => {
    const page = new PdfPage();
    page.centered(60, 'BAŞVURU FORMU');
    page.table([30, 200, 380, 565], [80, 110, 140], [['Ad', 'Soyad', 'Okul'], ['Bir', 'İki', 'Üç']]);
    const { pageSetup } = await convert(page);
    assert.ok(pageSetup.leftMargin <= 31 && pageSetup.rightMargin <= 31, `margins ${pageSetup.leftMargin} and ${pageSetup.rightMargin}`);
});

test('a deeply indented first line belongs to its paragraph', async () => {
    const page = new PdfPage();
    let y = page.paragraph(80, prose('Önce', 45), { justify: true, right: 523 });
    justified(page, 272, y, 'Taraflar arasındaki alacak davasının');
    page.paragraph(y + 18, 'yapılan yargılaması sonunda davacı vekili davalının ödemediği bedeli ileri sürerek davanın kabulüne karar verilmesini istemiştir.', { justify: true, right: 523 });
    const parsed = await convert(page);
    assert.equal(texts(parsed).length, 2);
    assert.deepEqual(layoutOf(find(parsed, 'Taraflar')), ['justify', 0, 200, 0]);
});

test('centered and right-aligned paragraphs of several lines are whole; titles on lines of their own are not joined', async () => {
    const page = new PdfPage();
    page.centered(80, 'T.C.', { font: 'B' }).centered(98, 'ÖRNEK MAHKEMESİ', { font: 'B' });
    page.centered(140, 'Uyuşmazlık konusu alacağın davalıdan tahsili istemiyle açılan davada verilen');
    page.centered(158, 'yetkisizlik kararının kaldırılması istemimizin sunulmasından ibaret dilekçenin');
    page.centered(176, 'ekleridir ve gereği arz olunur');
    let y = page.paragraph(220, prose('Metin', 45), { justify: true, right: 523 });
    page.right(523, y + 20, 'Bu satırlar sayfanın sağ kenarına yaslanmış olup ilk satırı uzunca olarak').right(523, y + 38, 'yazılıdır');
    const parsed = await convert(page);
    const [court, name, title, , signed] = written(parsed);
    assert.deepEqual([textOf(court), textOf(name)], ['T.C.', 'ÖRNEK MAHKEMESİ']);
    assert.match(textOf(title), /verilen yetkisizlik .* dilekçenin ekleridir ve gereği arz olunur$/);
    assert.match(textOf(signed), /olarak yazılıdır$/);
    assert.deepEqual([title.alignment, signed.alignment], ['center', 'right']);
});

// Lines as a program writes them that draws the space each wrapped line ends with
const RIGHT_ALIGNED = ['Bu yazı sayfanın sağ kenarına yaslanmış olup iki satır tutan uzunca bir', 'açıklamadan ibarettir ve son satırı da sayfanın bir ucundan ötekine uzanır.',
    'Ardından gelen metin yine sağa yaslanmış başka bir paragraftır ve burada hemen', 'biter.'];
const drawnLines = isEnd => {
    const page = new PdfPage();
    let y = 80;
    for (const paragraph of [['Birinci metin sayfanın solundan başlar ve satır sonunda bölünerek sürer', 've alt satırda kısaca biter.'],
        ['İkinci metin de sayfanın solundan başlar ve satır sonunda bölünerek yine', 'sürer ve alt satırda biter.']]) {
        paragraph.forEach((text, i) => page.text(72, y + i * 13.8, text + (isEnd(text) ? '' : ' ')));
        y += paragraph.length * 13.8;
    }
    RIGHT_ALIGNED.forEach((text, i) => page.text(523 - widthOf(text, 12), y + i * 13.8, text + (isEnd(text) ? '' : ' ')));
    return page;
};

test('a full last line ends its paragraph where the document draws a space only where lines wrap', async () => {
    const parsed = await convert(drawnLines(text => text.endsWith('.')));
    assert.deepEqual(texts(parsed).slice(2), [RIGHT_ALIGNED.slice(0, 2).join(' '), RIGHT_ALIGNED.slice(2).join(' ')]);
    assert.deepEqual(written(parsed).slice(2).map(layoutOf), [['right', 0, 0, 0], ['right', 0, 0, 0]]);
});

test('a missing space at the end of one full line says nothing where paragraphs end with a space too, or no line does', async () => {
    const full = RIGHT_ALIGNED[1];
    for (const isEnd of [text => text === full, () => true, () => false]) {
        assert.deepEqual(texts(await convert(drawnLines(isEnd))).slice(2), [RIGHT_ALIGNED.join(' ')]);
    }
});

test('two words set apart to fill a line of the second of two justified columns have no tab between them', async () => {
    const page = new PdfPage();
    const text = `${prose('Metin', 24)} Borçlunun açıkça yapmaksızın kaçınması değerlendirilmelidir ${prose('Uyuşmazlık', 24)}`;
    for (const left of [72, 318]) page.paragraph(80, text, { left, right: left + 205, justify: true });
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed), [text, text]);
    assert.ok(written(parsed).every(paragraph => paragraph.alignment === 'justify'));
});

test('a wrapped line of a column that ends a sentence goes on, though the space after it stands between two columns', async () => {
    const page = new PdfPage();
    const column = (left, start) => {
        let y = 80;
        for (const n of [1, 2, 3]) {
            // The third line is full and ends a sentence
            const rows = [`${start} ${n} metni burada dar bir sütunda`, 'başlar ve satır sonlarında bölünerek', 'aşağıya doğru uzar gider. Bu cümle.', 'Sonraki cümle aynı paragrafta durur', 've burada biter.'];
            rows.forEach((text, i) => {
                if (i === rows.length - 1) page.text(left, y, text);
                else page.text(left, y, `${text} `, { wordSpacing: (213 - widthOf(text, 12)) / (text.split(' ').length - 1) });
                y += 13.8;
            });
        }
    };
    column(72, 'Sol');
    column(310, 'Sağ');
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed).map(text => text.slice(0, 5)), ['Sol 1', 'Sol 2', 'Sol 3', 'Sağ 1', 'Sağ 2', 'Sağ 3']);
});

test('an indented line is not centered because it ends as far from the margin as it starts', async () => {
    const page = new PdfPage();
    const even = 'Eşit boşluklu satır burada yer alır ve ortada durur gibi olsa da soldan başlar';
    const left = (595.28 - widthOf(even, 12)) / 2;
    lines(page, 80, 24, [[left, 'Kısa bir satır.'], [left, even], [left, 'Bir başka satır da buradadır.']]);
    page.paragraph(170, prose('Metin', 45), { justify: true, right: 523 });
    const parsed = await convert(page);
    assert.deepEqual(written(parsed).slice(0, 3).map(paragraph => paragraph.alignment === 'center'), [false, false, false]);
});

test('stretched spaces after a list number, or between two words, are no tabs', async () => {
    const page = new PdfPage();
    const address = 'https://www.ornek-site.example/kararlar/2024/uzun-adres-satiri/belge-12345';
    page.text(72, 80, '1.');
    justified(page, 90, 80, 'İlgili karar metnine şu adresten ulaşılabilir:');
    page.text(90, 98, address);
    justified(page, 72, 116, 'Bakınız burada:');
    page.text(72, 134, address);
    page.paragraph(152, prose('Metin', 60), { justify: true, right: 523 });
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed).slice(0, 2), [`1.→İlgili karar metnine şu adresten ulaşılabilir: ${address}`, `Bakınız burada: ${address}`]);
});

test('space between paragraphs of one line is written as space, not as line spacing', async () => {
    const page = new PdfPage();
    lines(page, 80, 21.8, Array.from({ length: 6 }, (_, i) => [72, `Soru ${i + 1}: Kısa cevap metni`]));
    const paragraphs = written(await convert(page));
    assert.ok(paragraphs.every(paragraph => paragraph.lineSpacing === 1));
    assert.ok(paragraphs.slice(1).every(paragraph => Math.abs(paragraph.spaceBefore - 8) <= 0.5));
});

test('table rows say nothing of the line spacing, and a cell keeps the space between its paragraphs', async () => {
    const page = new PdfPage();
    let y = page.paragraph(80, prose('Bir', 30), { right: 523, leading: 13.8 });
    y = page.paragraph(y + 9, prose('İki', 30, 3), { right: 523, leading: 13.8 });
    page.table([72, 122, 523], [y, ...Array.from({ length: 9 }, (_, i) => y + 26 * (i + 1))],
        Array.from({ length: 9 }, (_, i) => [`${i + 1}`, i === 8 ? 'Açıklama satırı' : 'Kalem']));
    page.text(127, y + 26 * 9 - 1, '');
    const parsed = await convert(page);
    assert.ok(Math.abs(find(parsed, 'İki').spaceBefore - 9) <= 1, `space ${find(parsed, 'İki').spaceBefore}`);
    const table = parsed.elements.find(element => element.type === 'table');
    assert.ok(table.rows.every(row => row.cells.every(cell => cell.paragraphs[0].lineSpacing === 1)));

    const boxed = new PdfPage();
    boxed.table([72, 523], [80, 200], [['Teslim alan']]);
    boxed.text(77, 125, 'İmza');
    const [cell] = (await convert(boxed)).elements.find(element => element.type === 'table').rows[0].cells;
    assert.ok(Math.abs(cell.paragraphs[1].spaceBefore - 16) <= 1, `space ${cell.paragraphs[1].spaceBefore}`);
});

test('the space above a paragraph is as large as on the page: not one point less, nor an empty line', async () => {
    const page = new PdfPage();
    let y = 80;
    for (const [start, space] of [['Bir', 6], ['İki', 3], ['Üç', 12], ['Dört', 0]]) {
        y = page.paragraph(y, prose(start, 30, start.length), { right: 523, justify: true, leading: 13.8 }) + space;
    }
    const parsed = await convert(page);
    assert.equal(parsed.elements.length, 4);
    assert.deepEqual(['İki', 'Üç', 'Dört'].map(start => Math.round(find(parsed, start).spaceBefore)), [6, 3, 12]);
});

test('a letter that starts halfway down the page is written there', async () => {
    const page = new PdfPage();
    page.centered(320, 'KAPAK BAŞLIĞI').centered(350, 'Ad Soyad');
    const parsed = await convert(page);
    const above = parsed.elements.findIndex(element => element.type === 'paragraph' && textOf(element) !== '');
    const space = parsed.pageSetup.topMargin + (parsed.elements[above].spaceBefore || 0) + above * 13.8;
    assert.ok(Math.abs(space - 308) <= 8, `${space} pt from the top`);
    assert.deepEqual(written(parsed).map(({ alignment }) => alignment), ['center', 'center']);
});

test('letters of another size do not split a paragraph', async () => {
    const page = new PdfPage();
    lines(page, 80, 14, [[72, 'Davalı şirket tarafından düzenlenen ve taraflarca imzalanan sözleşmenin ilgili hükümleri bu'],
        [72, 'dilekçenin ekinde yer almakta olup bu hükümlerin geçerli olmadığı yolundaki savunmaya karşı sunulan ve', { size: 10 }],
        [72, 'dosyada bulunan yazılı deliller incelenmelidir.', { size: 10 }]]);
    assert.equal(texts(await convert(page)).length, 1);
});

test('a line break in a justified paragraph starts a line, though its words reach the margin', async () => {
    const page = new PdfPage();
    const y = page.paragraph(80, prose('Metin', 45), { justify: true, right: 523 });
    justified(page, 72, y, 'Davacının talepleri aşağıda gösterilenlerden ibarettir');
    justified(page, 72, y + 18, 'Alacağın faiziyle birlikte davalıdan tahsiline ve yargılama giderlerinin hep');
    page.text(72, y + 36, 'yükletilmesine karar verilsin.');
    assert.deepEqual(texts(await convert(page)).slice(1).map(text => text.split(' ')[0]), ['Davacının', 'Alacağın']);
});

test('lines of dots or underscores to write on stay lines', async () => {
    const page = new PdfPage();
    const y = page.paragraph(80, prose('Metin', 45), { justify: true, right: 523 });
    const dots = '.'.repeat(75);
    lines(page, y, 18, [[72, dots], [72, dots], [72, '_'.repeat(75)], [72, 'Ben, yukarıda adı geçen kişi olarak bunları bildiririm.']]);
    assert.deepEqual(texts(await convert(page)).slice(1), [dots, dots, '_'.repeat(75), 'Ben, yukarıda adı geçen kişi olarak bunları bildiririm.']);
});

test('each footnote is a paragraph, also under a full line; a law number in one starts none', async () => {
    const page = new PdfPage();
    page.paragraph(80, prose('Metin', 60), { justify: true, right: 523 });
    page.line(72, 700, 216, 700);
    const small = { size: 9 };
    page.text(72, 712, '1', { size: 6 }).text(76, 715, 'Birinci dipnotun metni satırı dolduracak kadar uzun yazılmış olup burada devam etmekte ve sonra gelen hep', { ...small, wordSpacing: 0.6 });
    page.text(72, 727, '6100 sayılı Kanunun ilgili hükümlerine bakınız ve ayrıca bu konuda verilen kararlar incelensin yeniden hep.', small);
    page.text(72, 736, '2', { size: 6 }).text(76, 739, 'İkinci dipnotun metni.', small);
    const notes = texts(await convert(page)).slice(2);
    assert.deepEqual(notes.map(text => text.split(' ')[0]), ['1Birinci', '2İkinci']);
});

test('two lines of a paragraph on two pages keep the line spacing of the text', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    let y = 80;
    for (let i = 0; i < 7; i++) y = first.paragraph(y, prose(`Metin${i}`, 40, i), { justify: true, right: 523, leading: 21 });
    justified(first, 72, y, 'Ayrılan paragrafın birinci satırı sayfanın en altında bulunur ve cümle henüz bitmemiş');
    second.text(72, 80, 'olduğundan burada sürer.');
    second.paragraph(101, prose('Sonraki', 45), { justify: true, right: 523, leading: 21 });
    const split = find(await convert(first, second), 'Ayrılan');
    assert.match(textOf(split), /bitmemiş olduğundan burada sürer\.$/);
    assert.equal(split.lineSpacing, 1.5);
});

test('in ragged text the paragraph with the longest line is not justified', async () => {
    const page = new PdfPage();
    lines(page, 80, 14, [[72, 'Birinci paragrafın ilk satırı burada en uzağa kadar gider ve sonra devam'], [72, 'eder ama kısa kalır.']]);
    lines(page, 116, 14, [[72, 'İkinci paragraf satırı biraz kısadır ve burada sona ererek'], [72, 'devametmekten vazgeçer.']]);
    lines(page, 152, 14, [[72, 'Üçüncü paragrafta satır yine kısadır burada bitmek üzere'], [72, 'devametmekten vazgeçer.']]);
    const parsed = await convert(page);
    assert.deepEqual(written(parsed).map(({ alignment }) => alignment), ['left', 'left', 'left']);
});

test('a paragraph of one long line is indented by its first line, like the others', async () => {
    const page = new PdfPage();
    let y = page.paragraph(80, prose('Metin', 45), { indent: 35, justify: true, right: 523 });
    page.text(107, y, 'Yukarıda açıklanan nedenlerle davanın kabulünü saygıyla talep ederiz.');
    page.paragraph(y + 18, prose('Metin', 45, 4), { indent: 35, justify: true, right: 523 });
    assert.deepEqual(layoutOf(find(await convert(page), 'Yukarıda')), ['justify', 0, 35, 0]);
});

test('the margin is where the leftmost paragraphs start, though most lines are those of a list', async () => {
    const page = new PdfPage();
    page.text(72, 80, 'Listeden önceki paragraf.');
    lines(page, 98, 14, Array.from({ length: 9 }, (_, i) => [90, `${i + 1}. Madde metni burada yer alır${' ve sürer'.repeat(i % 4)}.`]));
    page.text(72, 230, 'Listenin arkasından gelen paragraf.');
    const parsed = await convert(page);
    assert.ok(Math.abs(parsed.pageSetup.leftMargin - 72) <= 1);
    assert.deepEqual(layoutOf(find(parsed, 'Listenin')), ['left', 0, 0, 0]);
    assert.equal(layoutOf(find(parsed, '1.'))[1], 18);
});

// Lines and small shapes drawn beside the text

const BLANK = /_{5,}/;
const underlined = parsed => written(parsed).flatMap(({ runs }) => runs.filter(run => run.underline).map(run => run.text));
const codesOf = parsed => Array.from(parsed.findings, ({ code }) => code);

test('blanks to fill in, drawn as lines beside a label, are written with underscores as wide', async () => {
    const page = new PdfPage();
    page.text(72, 100, 'Adı Soyadı:').line(138, 102, 350, 102);
    page.text(72, 130, 'Adresi:').line(135, 137, 350, 137);
    page.text(72, 160, 'Tarih:').line(111, 162, 200, 162).text(203, 160, 'İmza:').line(236, 162, 350, 162);
    page.text(72, 190, 'Tutar').line(105, 192, 250, 192).text(253, 190, 'TL olarak ödenir.');
    // A value written on the line
    page.text(72, 220, 'Görevi: örnek görev adı').line(116, 222, 400, 222);
    page.text(72, 250, 'Son satır burada.');
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed).map(text => text.replace(/_{5,}/g, '__').replace(/→/g, ' ')), ['Adı Soyadı: __', 'Adresi: __', 'Tarih: __ İmza: __',
        'Tutar __ TL olarak ödenir.', 'Görevi: örnek görev adı __', 'Son satır burada.']);
    // An underscore is half the letter size wide
    assert.equal(textOf(find(parsed, 'Adı')).match(BLANK)[0].length, Math.floor(212 / 6));
    assert.deepEqual(underlined(parsed), ['örnek görev adı']);
    assert.ok(!codesOf(parsed).includes('pdfDrawings'));
});

test('a blank takes no more room than it has in an editor that draws letters whole points wide', async () => {
    const page = new PdfPage();
    const size = 11;
    // A Times New Roman space is 2.75 pt wide at 11 pt and an underscore 5.5, which round to 3 and 6
    page.text(72, 100, `Teslim:${' '.repeat(44)}Saat`, { size }).line(72 + widthOf('Teslim:', size), 102, 72 + widthOf(`Teslim:${' '.repeat(44)}`, size), 102);
    page.text(72, 130, 'Tarih:', { size }).line(111, 132, 300, 132);
    page.text(72, 160, 'İmza:', { size }).line(105, 162, 523, 162);
    page.paragraph(200, prose('Birinci', 60), { justify: true, right: 523, size });
    // At 12 pt both are whole, but a line up to the margin still ends just before it
    page.text(72, 400, 'Onay:').line(105, 402, 523, 402).text(72, 430, 'Adres:').line(111, 432, 303, 432);
    const parsed = await convert(page);
    const blank = start => textOf(find(parsed, start)).match(/_{5,}| {6,}/)[0].length;
    assert.equal(blank('Teslim'), Math.floor(121 / 3));
    assert.equal(blank('Tarih'), Math.floor(189 / 6 + 0.1));
    assert.equal(blank('Adres'), 32);
    for (const [start, label] of [['İmza', 33], ['Onay', 33]]) {
        const width = label + blank(start) * 6;
        assert.ok(width <= 450.5 && width > 435, `${start}: ${width}`);
    }
});

test('a blank is as long as its font\'s letters allow, and isn\'t cut to a stub at the right margin', async () => {
    const withText = page => {
        page.paragraph(200, prose('Birinci', 60), { justify: true, right: 523 });
        return page;
    };
    const blank = (parsed, start) => textOf(find(parsed, start)).match(/_{2,}| {6,}/)[0].length;
    // A Calibri underscore is 5.48 pt wide at 11 pt and its space 2.49, which round down, so both stay as many as Word's
    const calibri = '<< /Type /Font /Subtype /TrueType /BaseFont /Calibri /Encoding /WinAnsiEncoding /FirstChar 32 /LastChar 255 ' +
        `/Widths [226 ${Array(223).fill(500).join(' ')}] >>`;
    const page = new PdfPage().text(72, 100, 'Tarih:', { font: 'C', size: 11 }).line(108, 102, 300, 102);
    page.text(72, 130, `Teslim:${' '.repeat(44)}Saat`, { font: 'C', size: 11 }).line(110.5, 132, 110.5 + 44 * 2.486, 132);
    const { parsed } = await convertPdf(buildPdf([withText(page)], { fonts: { C: calibri } }));
    assert.equal(blank(parsed, 'Tarih'), Math.floor(192 / 5.478 + 0.1));
    assert.equal(blank(parsed, 'Teslim'), 44);

    // The label's letters are far wider in the editor than drawn here, so only a stub would fit after them
    const label = 'ANKARA ASLİYE HUKUK MAHKEMESİ HÂKİMLİĞİ DOSYA NUMARASI';
    const from = 72 + widthOf(label, 11) + 3;
    const full = await convert(withText(new PdfPage().text(72, 130, label, { size: 11 }).line(from, 132, 523, 132)));
    assert.equal(blank(full, 'ANKARA'), Math.floor((523 - from) / 6 + 0.1));
});

test('a line drawn away from the text is a line of its own; one with no room of its own is reported', async () => {
    const page = new PdfPage();
    let y = page.paragraph(80, prose('Birinci', 30), { justify: true, right: 523 });
    page.line(72, y + 20, 523, y + 20);
    y = page.paragraph(y + 50, prose('İkinci', 30), { justify: true, right: 523 });
    page.line(330, y + 60, 480, y + 60).text(375, y + 75, 'İmza / Tarih');
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed).map(text => text.split(' ')[0].replace(/_{5,}/, '__')), ['Birinci', '__', 'İkinci', '__', 'İmza']);
    assert.ok(Math.abs(written(parsed)[3].leftIndent - 258) <= 2);
    assert.ok(!codesOf(parsed).includes('pdfDrawings'));

    const tight = new PdfPage();
    tight.text(72, 80, 'Başlık').line(72, 83, 523, 83).text(72, 94, 'Çizginin hemen altındaki metin.');
    const { findings, elements } = await convert(tight);
    assert.equal(findings.find(({ code }) => code === 'pdfDrawings').count, 1);
    assert.deepEqual(texts({ elements }), ['Başlık', 'Çizginin hemen altındaki metin.']);
    assert.deepEqual(underlined({ elements }), []);
});

test('a line under the letterhead of every page is written once, or reported once', async () => {
    const pagesWith = at => Array.from({ length: 4 }, (_, i) => {
        const page = new PdfPage();
        page.text(72, 50, 'ÖRNEK HUKUK BÜROSU').line(72, at, 523, at);
        page.paragraph(100, prose(`Sayfa${'ABCD'[i]}`, 60, i * 5), { justify: true, right: 523 });
        return page;
    });
    const apart = await convert(...pagesWith(70));
    assert.equal(Array.from(apart.header).filter(paragraph => BLANK.test(textOf(paragraph))).length, 1);
    assert.ok(!texts(apart).some(text => BLANK.test(text)) && !codesOf(apart).includes('pdfDrawings'));
    const close = await convert(...pagesWith(53));
    assert.equal(close.findings.find(({ code }) => code === 'pdfDrawings').count, 1);
});

test('a dotted line between a text and an amount is a tab with a dot leader', async () => {
    const page = new PdfPage();
    page.text(72, 100, 'Toplam').draw('[1 3] 0 d').line(115, 100, 450, 100, 1).draw('[] 0 d').right(523, 100, '1.250,00 TL');
    page.paragraph(130, prose('Metin', 30), { justify: true, right: 523 });
    const parsed = await convert(page);
    assert.equal(texts(parsed)[0], 'Toplam→1.250,00 TL');
    assert.deepEqual(Array.from(written(parsed)[0].tabStops, ({ alignment, leader }) => [alignment, leader]), [[2, 1]]);
});

test('lines between the rows of a table without upright ones underline nothing', async () => {
    const page = new PdfPage();
    const rows = [['Sıra', 'Açıklama', 'Tutar'], ['1', 'Kira alacağı', '12.500,00'], ['2', 'Aidat borcu', '1.250,00'], ['3', 'Yakıt gideri', '750,00']];
    rows.forEach((row, i) => {
        row.forEach((text, k) => page.text([77, 163, 361][k], 100 + i * 14, text));
        for (const [from, to] of [[72, 158], [158, 356], [356, 525]]) page.line(from, 103.5 + i * 14, to, 103.5 + i * 14);
    });
    // The line of a frame, and the lower edge of a small box, aren't underlines either
    page.text(72, 200, 'Daha önce başvuru yapıldı mı?').line(180, 192, 191, 192).line(180, 203, 191, 203).line(180, 192, 180, 203).line(191, 192, 191, 203);
    const parsed = await convert(page);
    const [table] = parsed.elements.filter(element => element.type === 'table');
    const written = Array.from(table.rows, row => Array.from(row.cells, cell => Array.from(cell.paragraphs, textOf).join('|')));
    assert.deepEqual(written, rows);
    assert.ok(!table.rows.some(row => row.cells.some(cell => cell.paragraphs.some(paragraph => paragraph.runs.some(run => run.underline)))));
    assert.deepEqual(underlined(parsed), []);
    // The lines are the table's, so none was left out
    assert.ok(!parsed.findings.some(({ code }) => code === 'pdfDrawings'));
});

test('underlines are found whole: thick, dashed, wavy, drawn as a thin picture, or past the last letter', async () => {
    const page = new PdfPage();
    page.text(72, 100, 'Kalın çizgi').line(72, 103, 72 + widthOf('Kalın çizgi', 12), 103, 3.2);
    page.text(72, 130, 'Kesik çizgi');
    for (let x = 72; x < 72 + widthOf('Kesik çizgi', 12) - 2; x += 3.6) page.line(x, 132, x + 2, 132);
    const end = 72 + widthOf('Dalgalı çizgi', 12);
    const waves = Array.from({ length: Math.floor((end - 72) / 4) }, (_, i) => `${72 + i * 4 + 2} ${841.89 - 192 + (i % 2 ? 2 : 0)} ${72 + i * 4 + 2} ${841.89 - 192 + (i % 2 ? 2 : 0)} ${76 + i * 4} ${841.89 - 191} c`);
    page.text(72, 190, 'Dalgalı çizgi').draw(`q 0.5 w 72 ${841.89 - 191} m ${waves.join(' ')} S Q`);
    page.text(72, 220, 'Taşan çizgi').line(72, 222, 84 + widthOf('Taşan çizgi', 12), 222);
    page.text(72, 250, 'Resimli çizgi').picture(72, 251.5, 72 + widthOf('Resimli çizgi', 12), 252.5, { columns: 1, rows: 1 });
    page.text(72, 280, 'Çizgisiz satır');
    const parsed = await convert(page);
    assert.deepEqual(underlined(parsed), ['Kalın çizgi', 'Kesik çizgi', 'Dalgalı çizgi', 'Taşan çizgi', 'Resimli çizgi']);
});

test('a highlighter drawn as a thick stroke, and the color of a box around several lines, are kept', async () => {
    const page = new PdfPage();
    page.draw(`q 1 1 0 RG 12 w 72 ${841.89 - 96} m ${72 + widthOf('İşaretli satır', 12)} ${841.89 - 96} l S Q`).text(72, 100, 'İşaretli satır');
    page.fill(72, 130, 524, 200, '0.8 0.9 1');
    page.paragraph(150, prose('Kutudaki', 22), { left: 80, right: 515 });
    // A color behind some of its words shows on it
    page.fill(80, 225, 524, 290, '0.8 0.9 1').fill(90, 239, 90 + widthOf('Vurgulu', 12), 252, '1 1 0');
    page.text(90, 250, 'Vurgulu sözcük kutuda').text(90, 268, 'ikinci satır da kutudadır');
    page.paragraph(330, prose('Kutunun dışındaki', 30));
    const parsed = await convert(page);
    const colors = paragraph => [...new Set(paragraph.runs.map(run => run.background))];
    assert.deepEqual(colors(find(parsed, 'İşaretli')), ['#FFFF00']);
    assert.deepEqual(colors(find(parsed, 'Kutudaki')), ['#CCE6FF']);
    assert.equal(find(parsed, 'Vurgulu').runs[0].background, '#FFFF00');
    assert.deepEqual(colors(find(parsed, 'Kutunun')), [undefined]);
});

test('dots, rings and squares drawn left of a line are its bullets', async () => {
    const page = new PdfPage();
    page.paragraph(80, prose('Listeden önceki', 25));
    const circle = (x, y, r, paint) => {
        const [k, cy] = [r * 0.5523, 841.89 - y];
        page.draw(`${x + r} ${cy} m ${x + r} ${cy + k} ${x + k} ${cy + r} ${x} ${cy + r} c ${x - k} ${cy + r} ${x - r} ${cy + k} ${x - r} ${cy} c ` +
            `${x - r} ${cy - k} ${x - k} ${cy - r} ${x} ${cy - r} c ${x + k} ${cy - r} ${x + r} ${cy - k} ${x + r} ${cy} c h ${paint}`);
    };
    circle(90, 157, 2.3, '0 g f');
    page.text(102, 160, 'Birinci belge listede yer alır.');
    circle(90, 175, 2.3, '0 G 0.7 w S');
    page.text(102, 178, 'İkinci belge listede yer alır.');
    page.fill(88, 191, 92.5, 195.5, '0 0 0').text(102, 196, 'Üçüncü belge listede yer alır.');
    // Dots in a row lead to something, they mark no item
    for (let i = 0; i < 12; i++) circle(150 + i * 8, 227, 0.9, '0 g f');
    page.text(72, 230, 'Noktalı satır').text(250, 230, 'devam eder.');
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed).slice(1, 4), ['•→Birinci belge listede yer alır.', '○→İkinci belge listede yer alır.', '▪→Üçüncü belge listede yer alır.']);
    assert.ok(!texts(parsed).slice(4).some(text => /[•○▪]/.test(text)));
    const item = find(parsed, '•');
    assert.deepEqual([item.leftIndent + (item.firstLineIndent || 0), item.tabStops[0].position].map(Math.round), [16, 30]);
});

test('a line past the edge the others wrap at does not cut the paragraph after it', async () => {
    const page = new PdfPage();
    // A word as wide as it takes to end a line `width` from its start
    const ending = (text, width) => `${text} ${'n'.repeat(Math.round((width - widthOf(`${text} `, 12)) / widthOf('n', 12)))}`;
    const y = page.paragraph(80, prose('Önceki', 60));
    lines(page, y + 14, 14, [[72, ending('Aşan paragrafın ilk satırı burada yazılıdır ve', 444)],
        [72, ending('ikinci satırı ötekilerin kenarını geçer', 462)], [72, 'ihtarname sonu.']]);
    lines(page, y + 56, 14, [[72, ending('Sonraki paragrafın ilk satırı da burada yazılıdır', 450)],
        [72, ending('ihtarname gönderilmiş ve teslim', 418)], [72, 'alacak tahsil edilmiştir.']]);
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed).map(text => text.split(' ')[0]), ['Önceki', 'Aşan', 'Sonraki']);
});

test('short lines centered on each other beside the margin are one paragraph where they fill their width', async () => {
    const page = new PdfPage();
    page.paragraph(80, prose('Önceki', 40), { justify: true, right: 523 });
    const centeredAt = (y, text) => page.text(433 - widthOf(text, 12) / 2, y, text);
    centeredAt(200, 'Davacı şirket yetkilisi adına');
    centeredAt(214, 'vekaleten imzalayan Av. Ad Soyad');
    centeredAt(228, 've Av. Örnek Kişi burada');
    // Titles over a name have room left
    centeredAt(280, 'Davacı Vekili');
    centeredAt(294, 'Av. Ad Soyad');
    const parsed = await convert(page);
    const block = find(parsed, 'Davacı şirket');
    assert.equal(textOf(block), 'Davacı şirket yetkilisi adına vekaleten imzalayan Av. Ad Soyad ve Av. Örnek Kişi burada');
    assert.equal(block.alignment, 'center');
    assert.ok(block.leftIndent > 260);
    assert.equal(textOf(find(parsed, 'Davacı Vekili')), 'Davacı Vekili');
});

test('a paragraph of two lines wraps at the edge the longer ones above it show', async () => {
    const page = new PdfPage();
    page.text(72, 90, 'Davacı vekili olarak sunduğumuz bu dilekçede uyuşmazlığın özetini').text(72, 108, 'taleplerimizi mahkemenizin bilgisine arz ederiz.');
    const y = page.paragraph(144, prose('Metin', 45), { right: 480 });
    // Amounts further out set the page's edge
    page.text(72, y + 20, 'Toplam').right(544, y + 20, '1.250,00 TL').text(72, y + 40, 'Faiz').right(544, y + 40, '250,00 TL');
    lines(page, y + 90, 14, [[72, 'Yukarıda açıklanan nedenlerle dair haklarımız saklı kalarak davanın'], [72, 'kabulüne karar verilmesini talep ederiz.']]);
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed).map(text => text.split(/[ →]/)[0]), ['Davacı', 'Metin', 'Toplam', 'Faiz', 'Yukarıda']);
});

/** The lines of a paragraph whose words don't fill the line, as text set flush left is */
const ragged = (page, y, texts, x = 72, leading = 18) => lines(page, y, leading, texts.map(text => [x, text]));

test('a paragraph set flush left in a justified document stays whole where a name goes on in the next line', async () => {
    const page = new PdfPage();
    let y = page.paragraph(80, prose('Birinci', 60), { justify: true, right: 523 });
    // Every line stops short, and the next begins with a capital or a figure in the middle of the sentence
    y = ragged(page, y + 6, ['Mesleki Deneyim: Diploma bilgileri, gidilen kurslar ve eğitim bilgileri, Posta', 'Kodu ile adres numarası istenmiştir.']);
    y = ragged(page, y + 6, ['Bu sözleşmeden doğan anlaşmazlıkların çözümünde yetkili olan mahkeme Ankara', 'Mahkemeleridir. Bilirkişi raporunda hesap edilen toplam alacak tutarının ise', '45.000 TL olduğu görülmektedir.']);
    // A finished sentence, or a label, still starts a paragraph
    y = ragged(page, y, ['Yukarıda sayılan belgelerin aslı istenildiğinde mahkemeye ayrıca sunulacaktır.', 'Uyuşmazlıkların çözümü için bilirkişi incelemesi yapılmalıdır.']);
    ragged(page, y, ['Deliller : Tanık beyanları, keşif, bilirkişi incelemesi, ticari defter ve kayıt', 'Konu : Alacak istemidir']);
    assert.deepEqual(texts(await convert(page)).slice(1).map(text => `${text.split(' ')[0]} ${text.split(' ').pop()}`),
        ['Mesleki istenmiştir.', 'Bu görülmektedir.', 'Yukarıda sunulacaktır.', 'Uyuşmazlıkların yapılmalıdır.', 'Deliller kayıt', 'Konu istemidir']);
});

test('a justified line a few points short of the margin goes on in the middle of a sentence', async () => {
    const page = new PdfPage();
    const rows = ['Yukarıda yer alan mevzuat hükümleri gereğince ve bu çerçevede belirlenen', 'bedel hakkında verilen kararda kurul tarafından çıkarılan Tebliğin uygulanan',
        'Dördüncü maddesinde yer alan hüküm değerlendirilmiş ve sonuçta davanın bu', 'nedenle reddine karar verilmesi gerektiği sonucuna oybirliğiyle varılmıştır'];
    rows.forEach((text, i) => justified(page, 72, 80 + i * 18, text, i === 1 ? 517 : 523));
    page.text(72, 152, 've karar kesinleşmiştir.');
    page.paragraph(176, prose('Metin', 60), { justify: true, right: 523 });
    const [paragraph] = written(await convert(page));
    assert.match(textOf(paragraph), /^Yukarıda .* Tebliğin uygulanan Dördüncü .*kesinleşmiştir\.$/);
    assert.equal(paragraph.alignment, 'justify');
});

test('a centered heading as wide as the page is not joined with the heading at the margin under it', async () => {
    for (const heading of ['ÖRNEK ANADOLU NÖBETÇİ ASLİYE HUKUK MAHKEMESİ SAYIN HÂKİMLİĞİNE', 'ÖRNEK ANADOLU NÖBETÇİ ASLİYE HUKUK MAHKEMESİ SAYIN BAŞKANLIĞI HÂKİMLİĞİNE']) {
        const page = new PdfPage();
        page.centered(80, heading, { font: 'B' });
        page.text(72, 98, 'AÇIKLAMALAR', { font: 'B' });
        page.paragraph(116, prose('Metin', 60), { justify: true, right: 523.28 });
        const [title, label] = written(await convert(page));
        assert.deepEqual([title, label].map(textOf), [heading, 'AÇIKLAMALAR']);
        assert.deepEqual([title.alignment, label.alignment], ['center', 'left']);
    }
    // One in small letters can start further in by its indent alone
    const page = new PdfPage();
    page.text(102, 80, 'Kayıtlara İlişkin Kişisel Verilerin Korunması Kanunu Uygulaması Kuralı', { font: 'B', size: 11.2 });
    page.text(72, 98, 'Kapsamındaki Metin', { font: 'B', size: 11.2 });
    page.paragraph(130, prose('Metin', 60), { justify: true, right: 523 });
    assert.match(texts(await convert(page))[0], /Kuralı Kapsamındaki Metin$/);
});

test('a quotation of two lines, set in on both sides, is one paragraph', async () => {
    const page = new PdfPage();
    page.paragraph(80, prose('Birinci', 40), { justify: true, right: 523 });
    ragged(page, 170, ['Davalının beyanına göre müvekkil haftada altı gün, günde tam on iki', 'saat çalışmıştır.'], 108);
    page.paragraph(220, prose('Sonraki', 40), { justify: true, right: 523 });
    const [, quotation, next] = written(await convert(page));
    assert.match(textOf(quotation), /on iki saat çalışmıştır\.$/);
    assert.deepEqual(layoutOf(quotation), ['left', 36, 0, 36]);
    assert.match(textOf(next), /^Sonraki/);
});

test('an amount over the line above a total is underlined, with no blank before it, and each row is its own', async () => {
    const page = new PdfPage();
    const y = page.paragraph(80, prose('Metin', 40), { justify: true, right: 523 });
    [['Asıl alacak', '10.000,00 TL'], ['KDV', '2.000,00 TL'], ['Toplam', '12.000,00 TL']].forEach(([label, amount], i) => {
        page.text(72, y + 20 + i * 18, label).right(500, y + 20 + i * 18, amount);
        if (i > 0) page.line(400, y + 25 + i * 18, 500, y + 25 + i * 18);
    });
    const rows = written(await convert(page)).slice(1);
    assert.deepEqual(rows.map(textOf), ['Asıl alacak→10.000,00 TL', 'KDV→2.000,00 TL', 'Toplam→12.000,00 TL']);
    assert.deepEqual(rows.map(({ runs }) => Boolean(runs[runs.length - 1].underline)), [false, true, true]);
});

test('lines to sign on that stand next to each other are all written', async () => {
    const page = new PdfPage();
    const y = page.paragraph(80, prose('Metin', 40), { justify: true, right: 523 });
    [[72, 'Kiraya Veren'], [230, 'Kiracı'], [400, 'Kefil']].forEach(([x, name]) => page.line(x, y + 60, x + 110, y + 60).text(x, y + 74, name));
    const parsed = await convert(page);
    assert.match(texts(parsed)[1], /^_{15,}→_{15,}→_{15,}$/);
    assert.ok(!Array.from(parsed.findings).some(({ code }) => code === 'pdfDrawings'));
});

test('the point of a number or an abbreviation before the dots of a contents list stays', async () => {
    const page = new PdfPage();
    [['MADDE 5. ', '12'], ['Giriş vb. ', '14'], ['Sonuç ', '15']].forEach(([title, number], i) => {
        const dots = Math.floor((451 - widthOf(`${title} ${number}`, 12)) / 6);
        page.text(72, 80 + i * 18, title + '.'.repeat(dots)).right(523, 80 + i * 18, number);
    });
    assert.deepEqual(texts(await convert(page)), ['MADDE 5.→12', 'Giriş vb.→14', 'Sonuç→15']);
});

test('items of one word have the tab after their bullets that longer ones have', async () => {
    const page = new PdfPage();
    ['Tanık beyanları', 'Keşif'].forEach((text, i) => page.fill(90, 95 + i * 18, 94, 99 + i * 18, '0 0 0').text(104, 100 + i * 18, text));
    assert.deepEqual(texts(await convert(page)), ['▪→Tanık beyanları', '▪→Keşif']);
});

test('a line through words neither underlines the line above nor is a blank on it', async () => {
    const page = new PdfPage();
    const strike = (x, y, text, before) => page.line(x + widthOf(before, 12), y - 3.2, x + widthOf(before + text, 12), y - 3.2, 0.6);
    // Single-spaced, under words and under the end of a short line
    page.text(72, 100, 'Taraflar bedelin tamamında anlaşmıştır.').text(72, 113.8, 'Kira bedeli 10.000 TL yerine 12.000 TL olur.');
    strike(72, 113.8, '10.000 TL', 'Kira bedeli ');
    page.text(72, 160, 'Süre:').text(72, 173.8, 'Kiralananda bir yıl için iki yıl oturulur.');
    strike(72, 173.8, 'bir yıl', 'Kiralananda ');
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed), ['Taraflar bedelin tamamında anlaşmıştır.', 'Kira bedeli 10.000 TL yerine 12.000 TL olur.',
        'Süre:', 'Kiralananda bir yıl için iki yıl oturulur.']);
    const runs = written(parsed).flatMap(paragraph => Array.from(paragraph.runs));
    assert.deepEqual(runs.filter(run => run.strike).map(run => run.text), ['10.000 TL', 'bir yıl']);
    assert.ok(!runs.some(run => run.underline));
});

test('text that stands only in the right part of the page keeps ordinary margins', async () => {
    for (const x of [240, 290, 430]) {
        const parsed = await convert(new PdfPage().text(x, 200, 'Av. Örnek Ad').text(x, 216, 'Davacı Vekili').text(x, 232, '(e-imzalıdır)'));
        assert.deepEqual(texts(parsed), ['Av. Örnek Ad', 'Davacı Vekili', '(e-imzalıdır)']);
        const { leftMargin, rightMargin } = parsed.pageSetup;
        assert.ok(leftMargin < 72 && rightMargin < 72, `${leftMargin} ${rightMargin}`);
        assert.ok(written(parsed).every(paragraph => Math.abs(paragraph.leftIndent + leftMargin - x) < 3));
    }
    const right = await convert(new PdfPage().right(523, 90, 'EK-1'));
    assert.equal(written(right)[0].alignment, 'right');
});

test('totals after typed dots are lines of their own, each with a leader; dots in a sentence stay', async () => {
    const page = new PdfPage();
    const total = (y, text, value) => {
        const from = 72 + widthOf(`${text} `, 12);
        page.text(72, y, `${text} ${'.'.repeat(Math.floor((523 - widthOf(value, 12) - from) / 6))}`).right(523, y, value);
    };
    total(100, 'Ara toplam', '120.500,00 TL');
    total(118, 'KDV', '%20');
    total(136, 'Ödeme günü', '12.03.2025');
    total(154, 'Teslim alan', 'Örnek Ad Soyad');
    page.text(72, 172, 'Yukarıdaki tutarlar taraflarca kabul edilmiştir.');
    justified(page, 72, 210, 'İşyerinde .../.../2024 gününden beri ........................ Şirketinde');
    page.text(72, 228, 'çalışmakta olduğumu bildiririm.');
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed), ['Ara toplam→120.500,00 TL', 'KDV→%20', 'Ödeme günü→12.03.2025', 'Teslim alan→Örnek Ad Soyad',
        'Yukarıdaki tutarlar taraflarca kabul edilmiştir.',
        'İşyerinde .../.../2024 gününden beri ........................ Şirketinde çalışmakta olduğumu bildiririm.']);
    assert.deepEqual(Array.from(find(parsed, 'KDV').tabStops, ({ alignment, leader }) => [alignment, leader]), [[2, 1]]);
});

test('dots before any short text are leaders beside each other, but a sentence goes on after them', async () => {
    const page = new PdfPage();
    const row = (y, text, value) => {
        const from = 72 + widthOf(`${text} `, 12);
        return page.text(72, y, `${text} ${'.'.repeat(Math.floor((520 - widthOf(value, 12) - from) / 6))}`).right(523, y, value);
    };
    const rows = [['Tarih', '../../20..'], ['Süre', '3 ay'], ['Taraf', 'a) Davacı'], ['Vekâlet', '2.000,00 TL.'], ['Not', 'yok']];
    rows.forEach(([text, value], i) => row(100 + i * 18, text, value));
    page.text(72, 190, 'Yukarıdaki bilgiler taraflarca doldurulur.');
    // The name that follows a blank wraps before its next capital, at the right edge
    row(230, 'Davacının talebi üzerine', 'Örnek Hukuk');
    page.text(72, 248, 'Mahkemesi Başkanlığına gönderilen yazıya cevap verilmiştir.');
    const parsed = await convert(page);
    const [sentence, ...others] = texts(parsed).reverse();
    assert.deepEqual(others.reverse(), [...rows.map(own => own.join('→')), 'Yukarıdaki bilgiler taraflarca doldurulur.']);
    assert.match(sentence, /^Davacının talebi üzerine \.{30,} ?Örnek Hukuk Mahkemesi Başkanlığına/);
});

test('a label under a line of labels and values starts a line, however full that one is', async () => {
    const page = new PdfPage();
    page.paragraph(80, prose('Metin', 40), { right: 523 });
    page.text(72, 200, 'Müşteri: Örnek Ad').text(320, 200, 'IBAN: TR00 0000 1111 2222 3333');
    page.text(72, 218, 'Dönem: 01.03.2023 - 31.05.2023');
    // What wraps out of an address isn't one
    page.text(72, 260, 'ADRES').text(180, 260, ': Deneme Mah. Örnek Cad. Uzunca Sokak Yeşilce Apt. No: 25');
    page.text(72, 278, 'Daire: 3 Örnekkent');
    // A sentence beside a label wraps before a word and a colon too
    page.text(72, 310, 'KONU').text(180, 310, ': Örnek Asliye Hukuk Mahkemesinin verdiği ve bize ulaşan');
    page.text(72, 328, 'Karar No: 2021/456 sayılı ilamın kaldırılmasıdır.');
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed).slice(1), ['Müşteri: Örnek Ad→IBAN: TR00 0000 1111 2222 3333', 'Dönem: 01.03.2023 - 31.05.2023',
        'ADRES→: Deneme Mah. Örnek Cad. Uzunca Sokak Yeşilce Apt. No: 25 Daire: 3 Örnekkent',
        'KONU→: Örnek Asliye Hukuk Mahkemesinin verdiği ve bize ulaşan Karar No: 2021/456 sayılı ilamın kaldırılmasıdır.']);
});

test('a heading centered over narrow columns is a line of its own over their first row', async () => {
    const page = new PdfPage();
    page.paragraph(80, prose('Metin', 40), { right: 523 });
    page.text(90, 200, 'Sıra').text(240, 200, 'Kalem').text(420, 200, 'Tutar');
    page.text(99, 216, '1').text(136, 216, 'Tebligat gideri').text(445, 216, '1.250,00');
    page.text(99, 232, '2').text(136, 232, 'Keşif harcı').text(454, 232, '812,50');
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed).slice(1), ['Sıra→Kalem→Tutar', '1→Tebligat gideri→1.250,00', '2→Keşif harcı→812,50']);
});

test('text on white painted over a dark area has no background', async () => {
    const page = new PdfPage();
    page.fill(72, 90, 400, 140, '0 0 0').fill(73, 91, 399, 139, '1 1 1').text(80, 108, 'Çerçevedeki ilk satır').text(80, 126, 've ikinci satır');
    page.fill(72, 200, 400, 250, '1 1 1').fill(72, 200, 400, 250, '0.1 0.2 0.4');
    page.text(80, 218, 'Koyu kutudaki açık yazı', { color: '1 1 1' }).text(80, 236, 'ikinci satırıyla', { color: '1 1 1' });
    const parsed = await convert(page);
    const looks = start => Array.from(find(parsed, start).runs, ({ color, background }) => [color || null, background || null]);
    assert.deepEqual(looks('Çerçevedeki'), [[null, null]]);
    assert.deepEqual(looks('Koyu'), [['#FFFFFF', '#1A3366']]);
    // Of two colors the one painted last shows
    const marked = new PdfPage().fill(72, 90, 400, 112, '0.1 0.2 0.4').fill(78, 94, 160, 110, '1 1 0').text(80, 106, 'Vurgulu söz');
    assert.deepEqual(Array.from(find(await convert(marked), 'Vurgulu').runs, ({ background }) => background), ['#FFFF00']);
});

test('a blank of small dots set far apart is written, a pattern of them isn\'t', async () => {
    const dots = (page, y, gap, count = 60) => {
        for (let i = 0; i < count; i++) page.fill(130 + i * gap, y - 0.8, 130.8 + i * gap, y, '0 0 0');
        return page;
    };
    const body = 'Taraflar bu tutanağı birlikte okuyup imzalamıştır.';
    for (const gap of [3, 5]) {
        const parsed = await convert(dots(new PdfPage().text(72, 80, body).text(72, 120, 'Ad Soyad:'), 120, gap).text(72, 160, body));
        assert.ok(texts(parsed).some(text => /^Ad Soyad:.*_{8}/.test(text)), `${gap}: ${texts(parsed).join('|')}`);
    }
    const pattern = new PdfPage().text(72, 80, body);
    for (let row = 0; row < 12; row++) dots(pattern, 200 + row * 4, 4);
    assert.ok(!texts(await convert(pattern)).join('').includes('___'));
});

test('the words of a justified paragraph in a narrow column keep their order, however far apart they stand', async () => {
    const page = new PdfPage();
    const rows = ['kayıt ile sunulan taraf', 'raporu (Ek-10) ve karar', 'değerlendirildiğinde iddia'];
    rows.forEach((text, i) => justified(page, 70, 100 + i * 17, text, 290));
    page.text(70, 151, 'ispatlanamamıştır.').text(70, 191, '2. MADDİ ZARAR', { font: 'B' }).text(70, 231, '3. TANIK ANLATIMLARI', { font: 'B' });
    const next = ['davalı taraf ve belge', 'imzalanan ve teslim bedel', 'sonra teslim alınan kayıt'];
    next.forEach((text, i) => justified(page, 70, 251 + i * 17, text, 290));
    page.text(70, 302, 'tutar ödenmiştir.');
    const parsed = await convert(page);
    assert.equal(texts(parsed)[0], `${rows.join(' ')} ispatlanamamıştır.`);
    assert.equal(texts(parsed).at(-1), `${next.join(' ')} tutar ödenmiştir.`);
});

test('a bold label that all but reaches the values\' tab stop is parted from its value', async () => {
    const page = new PdfPage();
    const rows = [['DAVACI', 'Lale Örnek'], ['DAVA DEĞERİ:', '12.500,00 TL'], ['KONU', 'İtirazın iptali'], ['ADRES', 'Örnek Mahallesi']];
    const x = 71 + widthOf(rows[1][0], 12) + 0.02;
    rows.forEach(([label, value], i) => page.text(71, 100 + i * 17, label, { font: 'B' }).text(x, 100 + i * 17, value));
    // A word bold in part, elsewhere and where no other row has a value
    page.text(71, 240, 'Yarı', { font: 'B' }).text(71 + widthOf('Yarı', 12), 240, 'sında kalan');
    const result = await convertPdf(buildPdf([page]));
    const lines = texts(result.parsed);
    for (const [label, value] of rows) assert.ok(lines.includes(`${label}→${value}`), lines.join('|'));
    assert.ok(lines.includes('Yarısında kalan'), lines.join('|'));
});

test('a heading over a line drawn for the next column has no blank before it', async () => {
    const page = new PdfPage();
    page.text(72, 80, prose('Taraflar', 9)).text(72, 130, 'Dönem', { font: 'B' }).text(260, 130, 'Ödenen', { font: 'B' }).line(200, 132, 380, 132);
    page.text(72, 170, 'Ad Soyad:').text(140, 170, 'Ayşe').line(130, 172, 300, 172).text(72, 210, prose('Kiracı', 9));
    const all = texts(await convert(page));
    const at = all.findIndex(text => text.includes('Dönem'));
    assert.ok(!/_/.test(all[at]), all.join('|'));
    // What is filled in beside its label still stands on a blank
    assert.ok(all.some(text => /^Ad Soyad:.*Ayşe/.test(text)));
});

test('a marker\'s color that starts in the space before a text is no box to tick', async () => {
    const page = new PdfPage().text(72, 100, prose('Taraflar', 9)).text(72, 130, '1-');
    page.fill(84, 120, 95.3, 133.8, '1 1 0').fill(95.3, 120, 190, 133.8, '1 1 0').text(95.3, 130, 'Hâl böyleyken').text(192, 130, 'mal sahibi onarımı üstlenmiştir.');
    assert.ok(!/[☐☑☒]/.test(texts(await convert(page)).join('|')));
});

test('a date broken over the page is whole past the header of the second page', async () => {
    const first = new PdfPage();
    let y = first.paragraph(100, prose('Taraflar', 60), { leading: 20 });
    while (y < 740) y = first.paragraph(y, prose('Kiracı', 24), { leading: 20 });
    first.text(72, 760, 'Banka şubesi kira bedelini ödemiştir ve icra memuru bu bedeli tam olarak 04-');
    const second = new PdfPage().centered(32, 'ÖRNEK BAROSU');
    second.text(72, 58, '01-2018 tarihinde elden almıştır.');
    second.paragraph(88, prose('Kefil', 40), { leading: 20 });
    const all = texts(await convert(first, second));
    assert.ok(all.some(text => text.includes('04-01-2018 tarihinde')), all.join('|'));
    assert.ok(all.some(text => text === 'ÖRNEK BAROSU') || !all.join('|').includes('BAROSU'));
});

/** Words from x on that end within a letter's width of a place, after some and before the last */
const filled = (x, end, from, { first = '', last = '' } = {}) => {
    const own = [first].filter(Boolean);
    const widthWith = more => widthOf([...own, ...more, last].filter(Boolean).join(' '), 12);
    for (let i = from; x + widthWith([WORDS[i % WORDS.length]]) < end - 40; i++) own.push(WORDS[i % WORDS.length]);
    const letters = Math.floor((end - x - widthWith(['a'])) / 6) + 1;
    return [...own, 'gerçekleştirilememişti'.slice(0, letters), last].filter(Boolean).join(' ');
};

test('a paragraph with an uneven right edge goes on after a sentence that ends where others break', async () => {
    const page = new PdfPage();
    let y = 90;
    [[517, 506, 509], [512, 505, 515], [507, 516, 510]].forEach((ends, k) => {
        ends.forEach((end, i) => page.text(72, y + i * 18, filled(72, end, k * 5 + i * 3)));
        page.text(72, y + 54, 'talep olunur.');
        y += 90;
    });
    // The next sentence starts with a word that would just have fitted before the furthest edge
    page.text(72, y, filled(72, 508, 2)).text(72, y + 18, filled(72, 512, 5, { last: 'gönderilmiştir.' })).text(72, y + 36, filled(72, 511, 4, { first: 'O' })).text(72, y + 54, 'talep olunur.');
    const all = texts(await convert(page));
    assert.ok(all.some(text => text.includes('gönderilmiştir. O ')), all.join('|'));
});

test('an indented first line that ends as far in as it starts and a next one at the margin are one paragraph', async () => {
    const page = new PdfPage();
    const y = page.paragraph(90, prose('Taraflar', 40), { justify: true, right: 523.8 }) + 10;
    page.text(108, y, filled(108, 490, 2, { last: 'etmiştir.' })).text(72, y + 18, filled(72, 524, 4, { first: 'Belgeler ve' })).text(72, y + 36, 'talep olunur.');
    page.paragraph(y + 70, prose('Kiracı', 40), { justify: true, right: 523.8 });
    const all = texts(await convert(page));
    assert.ok(all.some(text => text.includes('etmiştir. Belgeler')), all.join('|'));
});

test('a sentence that starts a line of a quotation starts no paragraph, though paragraphs start as far in', async () => {
    const page = new PdfPage();
    let y = 90;
    for (const start of ['Taraflar', 'Davacı', 'Kiracı']) y = page.paragraph(y, prose(start, 30), { indent: 36, justify: true }) + 8;
    const quote = [filled(108, 486, 1, { first: 'Kefil', last: 'etmiştir.' }), filled(108, 484, 6, { first: 'Bunun' }), filled(108, 484, 4), 'talep olunur.'];
    quote.forEach((text, i) => page.text(108, y + i * 18, text));
    page.paragraph(y + 110, prose('Kefil', 30), { indent: 36, justify: true });
    const all = texts(await convert(page));
    assert.ok(all.some(text => text.startsWith('Kefil') && text.endsWith('talep olunur.')), all.join('|'));
});

test('a line in bold whose sentence goes on in the next one is no heading', async () => {
    const page = new PdfPage();
    page.text(72, 90, filled(72, 516, 1)).text(72, 108, filled(72, 518, 5, { last: 'etmiştir.' }));
    page.text(72, 126, filled(72, 517, 9, { first: 'Kefil bunu bilmektedir. Kiracı' }), { font: 'B' }).text(72, 144, `${filled(72, 510, 3)}`).text(72, 162, 'talep olunur.');
    assert.equal(texts(await convert(page)).length, 1);
});

test('a text that starts right after its item\'s number, at a tab stop too near, keeps a space', async () => {
    const page = new PdfPage();
    page.text(72, 90, '9)').text(94, 90, prose('Kiracı', 5)).text(72, 110, '10)').text(72 + widthOf('10)', 12) + 0.4, 110, 'İcra memuru bedeli almıştır.').text(72, 130, '11)').text(72 + widthOf('11)', 12) + 0.4, 130, '5237 sayılı Kanun uygulanır.')
        .text(72, 160, 'VIII.').text(72 + widthOf('VIII.', 12) + 0.3, 160, 'Gerçekten de bedel ödenmiştir.');
    const all = texts(await convert(page));
    assert.deepEqual(all.slice(-3).map(text => text.replace('→', ' ')), ['10) İcra memuru bedeli almıştır.', '11) 5237 sayılı Kanun uygulanır.', 'VIII. Gerçekten de bedel ödenmiştir.']);
});

test('an item of a list isn\'t centered over the shorter one below it that has the same middle', async () => {
    const page = new PdfPage();
    const [upper, below] = ['· Kira sözleşmesi, ticaret sicil gazetesi', 'Kaza raporu (aslı gibidir).'];
    page.paragraph(90, prose('Taraflar', 30), { justify: true });
    page.text(102, 190, '· Tanık listesi').text(102, 208, '· Vergi levhası').text(102, 226, upper).text(102 + (widthOf(upper, 12) - widthOf(below, 12)) / 2, 244, below);
    page.text(102, 262, '· Fotoğraflar').paragraph(290, prose('Kiracı', 30), { justify: true });
    const items = written(await convert(page)).filter(paragraph => textOf(paragraph).startsWith('·'));
    assert.equal(items.length, 4);
    assert.ok(items.every(({ alignment }) => alignment !== 'center'), items.map(({ alignment }) => alignment).join(' '));
});

test('a date under another, further below it than the lines of the text beside them, starts an entry', async () => {
    const page = new PdfPage();
    const rows = [['06.07.2008', ['Yeni bir tarih belirlenmemiş olup taraflar bunu kabul eder.']], ['20.07.2009', [filled(172, 520, 3), 'usulüne uygun belgelenmiştir.']],
        ['12.11.2010', [filled(172, 520, 6), 'gecikmeden bildirilmiştir.']], ['16.01.2011', [filled(172, 520, 1), 'karara bağlanmıştır.']]];
    let y = 100;
    for (const [date, lines] of rows) {
        page.text(72, y, date, { font: 'B', size: 11 });
        lines.forEach((line, i) => page.text(172, y + i * 12.7, line, { size: 11 }));
        y += (lines.length - 1) * 12.7 + 19.4;
    }
    page.paragraph(y + 30, prose('Taraflar', 30), { justify: true });
    const all = texts(await convert(page));
    for (const [date, [first]] of rows) assert.ok(all.some(text => text.startsWith(`${date}→${first.slice(0, 20)}`)), all.join('|'));
});

test('a paragraph whose first line ends as far from the edge as it starts goes on with a line that fills the width', async () => {
    const page = new PdfPage();
    let y = 90;
    const indented = lines => {
        lines.forEach((line, i) => page.text(i === 0 ? 108 : 72, y + i * 14, line));
        y += lines.length * 14 + 6;
    };
    indented([filled(108, 519, 2), filled(72, 520, 5), 'talep olunur.']);
    indented([filled(108, 518, 7), filled(72, 520, 1), 'talep olunur.']);
    // The line under it reaches the edge itself
    const under = `2018/228 E. ${filled(72 + widthOf('2018/228 E. ', 12), 526, 8)}`;
    page.text(108, y, filled(108, 36 + widthOf(under, 12), 4, { last: 'Mahkemesinin' })).text(72, y + 14, under).text(72, y + 28, 'talep olunur.');
    const all = texts(await convert(page));
    assert.equal(all.length, 3, all.join('|'));
});

test('a line under the text of an item goes on with it, though it is a little further down than usual', async () => {
    const page = new PdfPage();
    page.paragraph(90, prose('Taraflar', 60), { size: 10, leading: 12 });
    const item = filled(120, 505, 3, { last: 'bağlamıştır;' });
    page.text(104, 230, 'c)').text(120, 230, item).text(120, 246.3, 'Hesap bilirkişisi ise bölümü ödememiştir.');
    page.paragraph(280, prose('Kiracı', 60), { size: 10, leading: 12 });
    const all = texts(await convert(page));
    assert.ok(all.some(text => text.startsWith('c)') && text.endsWith('ödememiştir.')), all.join('|'));
});

test('the letter of a case number at the start of a line is no item, though a list has its neighbors', async () => {
    const page = new PdfPage();
    page.text(72, 90, 'D. Tapu kaydı incelenmiştir.').text(72, 110, 'F. Vergi levhası incelenmiştir.');
    page.text(72, 150, filled(72, 522, 3)).text(72, 164, filled(72, 522, 1, { last: '2025/585' })).text(72, 178, filled(72, 522, 6, { first: 'E. sayılı' })).text(72, 192, 'karar verilmiştir.');
    page.paragraph(230, prose('Taraflar', 60), { justify: true });
    const all = texts(await convert(page));
    assert.ok(all.some(text => text.includes('2025/585 E. sayılı')), all.join('|'));
});

test('an item in uneven lines, the first of which reaches the edge of a justified text, stays one paragraph', async () => {
    const page = new PdfPage();
    page.paragraph(90, prose('Taraflar', 60), { justify: true });
    const first = 'Kiracı bedelin tamamını süresinde ödemiş olup makbuzlar dosyadadır ve';
    // Its spaces are the font's own, and it ends where the justified lines do
    const x = 523.3 - widthOf(first, 12);
    page.text(x - 20, 234, '2.').text(x, 234, first).text(x, 252, filled(x, 495, 3, { last: 'gerekmektedir.' })).text(x, 270, 'Mahkemece verilen karar kesindir.');
    page.paragraph(288, prose('Kiracı', 60), { justify: true });
    const all = texts(await convert(page));
    assert.ok(all.some(text => text.startsWith('2.') && text.endsWith('kesindir.')), all.join('|'));
});

test('an item set in at its first line goes on at the margin after a sentence, where paragraphs have space between them', async () => {
    const page = new PdfPage();
    let y = 90;
    const item = lines => {
        lines.forEach((line, i) => page.text(i === 0 ? 108 : 72, y + i * 18, line));
        y += lines.length * 18 + 10;
    };
    item([`1. ${filled(122, 519, 2)}`, filled(72, 520, 5), 'karar verilmiştir.']);
    item([`2. ${filled(122, 505, 4, { last: 'gelmiştir.' })}`, `Bilirkişi ${filled(72 + widthOf('Bilirkişi ', 12), 520, 1)}`, 'karar verilmiştir.']);
    item([`3. ${filled(122, 519, 7)}`, filled(72, 518, 3), 'karar verilmiştir.']);
    const all = texts(await convert(page));
    assert.equal(all.length, 3, all.join('|'));
    assert.ok(all[1].includes('gelmiştir. Bilirkişi'), all[1]);
});

test('the last item of a list alone at the top of a page stays apart from the one before it', async () => {
    const first = new PdfPage();
    const second = new PdfPage();
    first.paragraph(90, prose('Taraflar', 330), { justify: true });
    first.text(72, 740, `9. ${filled(90, 520, 2)}`).text(72, 758, 'karar verilmiştir.').text(72, 776, `10. ${filled(94, 515, 4, { last: 'gelmiştir.' })}`);
    second.text(72, 72, `11. ${filled(94, 520, 6)}`).text(72, 90, 'karar verilmiştir.').paragraph(120, prose('Kiracı', 60), { justify: true });
    const all = texts(await convert(first, second));
    assert.ok(all.some(text => text.startsWith('11.')), all.map(text => text.slice(0, 30)).join('|'));
});

test('a text set in as a whole goes on where two of its lines happen to be as wide as each other', async () => {
    const page = new PdfPage();
    page.paragraph(90, prose('Taraflar', 60));
    // Both hold the same words and one as wide as the other
    const words = filled(100, 465, 6);
    [filled(100, 488, 2), filled(100, 497, 4, { last: '25-04-2014' }), `${words} raporu`, `(Ek-5) ${words}`, 'karar verilmiştir.']
        .forEach((line, i) => page.text(100, 250 + i * 18, line));
    page.paragraph(360, prose('Kiracı', 60));
    const all = texts(await convert(page));
    assert.ok(all.some(text => text.includes('25-04-2014 ') && text.includes('raporu (Ek-5)')), all.join('|'));
});

test('a sentence whose line ends in the abbreviation before a number goes on, however far apart the lines are', async () => {
    const page = new PdfPage();
    const law = `${filled(108, 480, 2)} m.`;
    page.text(108, 100, law).text(72, 122, '318/2-b gereğince istem yerindedir.').text(108, 160, 'Kiracı bedeli ödemiştir.');
    page.paragraph(200, prose('Taraflar', 60), { size: 12, leading: 15.5 });
    const all = texts(await convert(page));
    assert.ok(all.some(text => text.includes('m. 318/2-b')), all.join('|'));
});

test('a line that stops a little short in the middle of a sentence, as close to the next as the others, goes on', async () => {
    const page = new PdfPage();
    let y = 90;
    const write = rows => {
        rows.forEach((row, i) => page.text(72, y + i * 18, row));
        y += rows.length * 18 + 10;
    };
    write([filled(72, 520, 1), filled(72, 519, 5), 'karar verilmiştir.']);
    // The next word would end 11 points before the edge
    write([filled(72, 509 - widthOf(' hekimi', 12), 2, { last: 'İşyeri' }), 'hekimi bildirmiştir.']);
    write([filled(72, 519, 3), filled(72, 520, 6), 'karar verilmiştir.']);
    const all = texts(await convert(page));
    assert.equal(all.length, 3, all.join('|'));
});

test('two lines of an item\'s text that end at one place are not centered where another ends elsewhere', async () => {
    const page = new PdfPage();
    page.text(72, 90, filled(72, 548, 1)).text(72, 114, filled(72, 547, 4)).text(72, 138, 'karar verilmiştir.');
    const level = `${filled(102, 516, 5, { first: 'Kiracı' })}.`;
    const rows = [filled(84, 541, 2, { first: '1.2 Nitekim' }), `${filled(102, 531, 3)}.`, level, level, `Tarafların ${filled(102, 480, 2)}`, `ihtarnamenin ${filled(102, 470, 4)}`];
    rows.forEach((row, i) => page.text(i === 0 ? 84 : 102, 170 + i * 24, row));
    page.text(102, 314, 'karar verilmiştir.').text(72, 346, filled(72, 547, 2)).text(72, 370, 'karar verilmiştir.');
    const all = texts(await convert(page));
    assert.equal(all.length, 3, all.join('|'));
});

test('the last word of an item in one column stays under its line beside a widely spaced text in the other', async () => {
    const page = new PdfPage().line(298, 60, 298, 400);
    const right = ['Tarafların sunduğu belgeler', 'incelenmiştir ve kayda alınmış', 'olup karar bekleniyor.'];
    [['Davalının beyanı ve ekleri', 'hazırdır.'], ['İhale şartnamesi ve taahhütname', 'aslı;'], ['Yapı kullanma izni ve projenin', 'örneği;']].forEach(([first, second], i) => {
        page.text(78, 88.5 + i * 62, '-').text(100, 88.5 + i * 62, first).text(100, 113.5 + i * 62, second);
    });
    [90, 152, 214].forEach((y, i) => page.text(334, y, right[i]).text(316, y + 25, 'giderleri üstlenmiştir.'));
    const all = texts(await convert(page)).join('|');
    for (const text of ['taahhütname aslı;', 'projenin örneği;']) assert.ok(all.includes(text), all);
});

test('what closes a bracket at the start of a line is no item of a list', async () => {
    const page = new PdfPage();
    page.text(72, 90, filled(72, 520, 1)).text(72, 106, `${filled(72, 440, 4)} (Ek-`).text(72, 122, '1) birlikte değerlendirilmiştir.');
    page.text(72, 150, '1) Birinci talep budur.').text(72, 178, '2) İkinci talep budur.');
    const all = texts(await convert(page));
    assert.equal(all.length, 3, all.join('|'));
    assert.match(all[0], /\(Ek- ?1\) birlikte değerlendirilmiştir\.$/);
});

test('the number of an item stays before its line under a heading that starts further in', async () => {
    const page = new PdfPage();
    page.text(72, 90, filled(72, 520, 1)).text(72, 104, 'karar verilmiştir.');
    page.text(107, 140, 'I- Özel Şartlar', { font: 'B' });
    ['Banka giderleri devretmiştir.', 'Mal sahibi ödemeyi üstlenmiştir.', 'Tedarikçi teslim etmiştir.'].forEach((text, i) => page.text(72, 157 + i * 23, `${i + 1}.`).text(92, 157 + i * 23, text));
    const all = texts(await convert(page));
    assert.ok(all.includes('I- Özel Şartlar'), all.join('|'));
    assert.ok(all.some(text => /^1\.\s?→?Banka/.test(text)), all.join('|'));
});

test('an indented first line that ends as far from the edge is not centered where the next word had no room', async () => {
    const page = new PdfPage();
    page.text(72, 90, filled(107, 515, 1)).text(72, 108, `${filled(72, 400, 4)}.`);
    page.text(107, 140, filled(107, 488, 2)).text(72, 158, `${filled(72, 520, 6, { first: 'kararında' })}.`);
    const parsed = await convert(page);
    assert.ok(Array.from(parsed.elements || parsed).every(({ alignment }) => alignment !== 'center'));
});

test('a numbered question in bold starts a paragraph after a full line', async () => {
    const page = new PdfPage();
    let y = 90;
    for (const [name, text, end] of [['Soru 1:', 'Taraflar kira bedelini ödemiş midir?', 0], ['Yanıt:', '', 519], ['Soru 2:', 'Belgeler süresinde sunulmuş mudur?', 0]]) {
        const x = 72 + widthOf(`${name} `, 12, 'B');
        page.text(72, y, name, { font: 'B' }).text(x, y, text || `${filled(x, end - 6, 3)}.`);
        y += 20;
    }
    page.text(72, y, `Yanıt: ${filled(110, 520, 5)}`).text(72, y + 20, 'talep olunur.');
    const all = texts(await convert(page));
    assert.ok(all.some(text => text.startsWith('Soru 2:')), all.join('|'));
});

test('an indented line over one back at the margin is not centered where their middles differ', async () => {
    const page = new PdfPage();
    page.text(72, 90, filled(72, 524, 1)).text(72, 108, filled(72, 522, 4)).text(72, 126, 'karar verilmiştir.');
    page.text(86, 160, filled(86, 514, 2)).text(72, 178, `${filled(72, 518, 5, { first: 'değerlendirilmiş' })}.`);
    const parsed = await convert(page);
    assert.ok(Array.from(parsed.elements || parsed).every(({ alignment }) => alignment !== 'center'));
});

test('a stretched first line beside a date has no columns where its wide spaces are alike', async () => {
    const page = new PdfPage();
    const write = (y, date, words, right, rest) => {
        page.text(60, y, date);
        const gap = (right - 160 - words.reduce((all, word) => all + widthOf(word, 12), 0)) / (words.length - 1);
        words.reduce((x, word) => { page.text(x, y, word); return x + widthOf(word, 12) + gap; }, 160);
        assert.ok(gap > 14.4 && gap < 20, `${gap}`);
        page.text(160, y + 16, rest);
    };
    for (const y of [220, 236, 252]) justified(page, 60, y, filled(60, 515, y));
    write(90, '01.02.2020', ['Kiracı', 'bedeli', 'ödemiş', 'ancak', 'makbuzu', 'süresi', 'içinde'], 523, 'değerlendirilmek üzere sunmamıştır.');
    write(130, '05.03.2020', ['Kiracı', 'bedeli', 'makbuzu', 'ödemiş', 'süresi', 'ancak', 'içinde'], 523, 'gerçekleştirilen keşifte atmıştır.');
    write(170, '09.04.2020', ['Taraflar', 'anlaşmış', 'fakat', 'kayıt', 'için', 'yeniden', 'gelip'], 523, 'gerçekleştirilmesi gereken işlem yapılmamıştır.');
    const all = texts(await convert(page));
    assert.ok(all.every(text => text.split('→').length <= 2), all.join('|'));
});

test('an item that stops short in a list whose lines reach the edge has ended, though a text hangs under it', async () => {
    const page = new PdfPage();
    let y = 90;
    const item = (mark, rows) => rows.forEach((row, i) => { if (i === 0) page.text(90, y, mark); if (i < rows.length - 1) justified(page, 114, y, row); else page.text(114, y, row); y += 16; });
    item('1.', [filled(114, 505, 1), 'karar verilmiştir.']);
    item('2.', [filled(114, 508, 4), 'karar verilmiştir.']);
    item('3.', [`${filled(114, 502, 3)}.`]);
    page.text(114, y, 'Tarafların anlaşması ayrıca tutanağa geçirilmiştir.');
    y += 16;
    item('4.', [filled(114, 505, 6), 'karar verilmiştir.']);
    const all = texts(await convert(page));
    assert.ok(all.some(text => text.startsWith('Tarafların anlaşması')), all.join('|'));
});

test('a line under words of one column underlines them though the other column\'s line stands higher', async () => {
    const page = new PdfPage();
    for (let i = 0; i < 8; i++) {
        page.text(72, 90 + i * 14, i === 3 ? 'kabul etmiştir. Banka' : 'Tarafların sunduğu belgeler', i === 3 ? { font: 'B' } : {});
        page.text(308, 86 + i * 14, 'incelenmiş ve karar verilmiştir');
    }
    page.line(72, 133.5, 72 + widthOf('kabul etmiştir. Banka', 12, 'B'), 133.5);
    const parsed = await convert(page);
    const runs = Array.from(parsed.elements || parsed).flatMap(({ runs: own }) => Array.from(own || []));
    assert.ok(runs.some(({ text, underline }) => underline && text.includes('etmiştir')), JSON.stringify(runs.map(({ text, underline }) => [text, underline])).slice(0, 600));
});

test('the border under a bold heading in the second column is no underline', async () => {
    const page = new PdfPage();
    for (let i = 0; i < 10; i++) page.text(72, 90 + i * 14, 'Tarafların sunduğu belgeler');
    page.text(308, 90, 'KİRA BEDELİNİN TESPİTİ', { font: 'B' }).line(308, 94, 523, 94);
    for (let i = 2; i < 10; i++) page.text(308, 90 + i * 14, 'incelenmiş ve karar verilmiştir ayrıca');
    const parsed = await convert(page);
    const runs = Array.from(parsed.elements || parsed).flatMap(({ runs: own }) => Array.from(own || [])).filter(({ text }) => text);
    assert.ok(runs.some(({ text }) => text.includes('TESPİTİ')) && !runs.some(({ text, underline }) => underline && text.includes('KİRA')));
});

test('a row under one whose label left no room for its tab starts a paragraph', async () => {
    const page = new PdfPage();
    page.text(65, 90, 'BORÇLUNUN ADRESİ', { font: 'B' }).text(65 + widthOf('BORÇLUNUN ADRESİ ', 12, 'B'), 90, ': Örnek Mah. Çiçek Cad. No: 160 K: 1 Yeni Şirin Örnekköy');
    [['VEKİLİ', 'Av. Ayşe Örnek'], ['İLGİLİ DOSYA', '2021/465'], ['VERGİ NO', '1234567890']].forEach(([label, value], i) => page.text(65, 109.4 + i * 19.4, label, { font: 'B' }).text(184, 109.4 + i * 19.4, `: ${value}`));
    let y = 200;
    for (let i = 0; i < 4; i++) { [filled(65, 497, i + 1), filled(65, 495, i + 3), 'karar verilmiştir.'].forEach((row, k) => page.text(65, y + k * 14.4, row)); y += 60; }
    const all = texts(await convert(page));
    assert.ok(all.some(text => text.startsWith('VEKİLİ')), all.slice(0, 3).join('|'));
});

test('a sentence that ends right at the edge goes on back at the margin, though it starts further in', async () => {
    const page = new PdfPage();
    const first = '1. KONU: Kiracı ödenmesi gereken bedeli makbuz karşılığında zamanında ödemiştir.';
    const right = 108 + widthOf(first, 12);
    page.text(108, 90, first);
    justified(page, 72, 107, 'Taraflar ayrıca sözleşmenin feshine ilişkin ihtarnamenin süresinde geldiğini', right);
    justified(page, 72, 124, 'tutanakla belirlemiş ve bu belgeleri dosyaya ekleyerek mahkemeye sunmuş', right);
    justified(page, 72, 141, 'olduklarından davanın esasına geçilmiş ve bilirkişi raporu alınmasına', right);
    page.text(72, 158, 'karar verilmiştir.');
    const all = texts(await convert(page));
    assert.equal(all.length, 1, all.map(text => text.slice(0, 50)).join('|'));
});

test('a bullet stays with its line under a text of one line as wide as the items\' lines', async () => {
    const page = new PdfPage();
    const rows = [['', filled(86, 520, 2)], ['*', filled(86, 518, 5)], ['*', filled(86, 515, 7)], ['*', filled(86, 517, 3)], ['', 'karar verilmiştir.']];
    rows.forEach(([mark, text], i) => {
        if (mark) page.text(40, 90 + i * 14, '*');
        page.text(86, 90 + i * 14, text);
    });
    const all = texts(await convert(page));
    assert.ok(!/^\*/.test(all[0]) && /^\*/.test(all[1]), all.map(text => text.slice(0, 30)).join('|'));
});

test('an amount goes on with its currency in the next line, though the sign alone had room', async () => {
    const page = new PdfPage();
    page.text(98, 90, '10.3. Okul idaresi yazışma kayıtlarını noter aracılığıyla devretmiş ve kiracıya').text(98, 108, 'bütün taraflarca ödenen bedelin toplamı olan ve bugün istenen 38.946,29')
        .text(98, 126, '$ tutarındaki bedel yönünden süre dolmamıştır.');
    const all = texts(await convert(page));
    assert.ok(all.some(text => text.includes('38.946,29 $ tutar')), all.join('|'));
});

test('a number at the start of a line is no item after a comma', async () => {
    const target = new PdfPage();
    const size = 11;
    target.text(72, 90, 'ÖRNEKÇİ, Sözleşme Üzerine Bir İnceleme ve Kapsam Sorunu, Deneme Hukuk Yayınları,', { size });
    target.text(100, 104, '6. Bası, Örnekşehir 2016.', { size });
    target.text(72, 118, 'DENEMECİ, Taşınmaz Üzerine Bir İnceleme ve Amaç Sorunu, İkinci Deneme Yayınları,', { size });
    target.text(100, 132, '2. Bası, Örnekşehir 2020.', { size });
    target.text(72, 146, 'ÖRNEKSEL, Kira Sorunu, Deneme Yayınları, Örnekşehir 2021.', { size });
    const { parsed: result } = await convertPdf(buildPdf([target]));
    assert.deepEqual(texts(result).map(text => text.slice(0, 8)), ['ÖRNEKÇİ,', 'DENEMECİ', 'ÖRNEKSEL']);
});

test('a label level with a paragraph of its own stays with it, under another paragraph of the row above', async () => {
    const target = new PdfPage();
    const [size, start] = [10, 200];
    const value = (y, lines) => lines.forEach((line, i) => target.text(start, y + i * 13, line, { size }));
    target.text(72, 100, 'Birinci Konu', { size });
    value(100, ['Örnek belge usulüne uygun biçimde hazırlanmış ve taraflara elden', 'teslim edilmiştir.']);
    value(130, ['Deneme bedeli iki ayrı taksitte ödenmiş ve ödeme örneği dosyaya', 'süresinde sunulmuştur.']);
    target.text(72, 156, 'İkinci Konu', { size });
    value(156, ['Aynı gün taraflar yeni bir toplantı yapmıştır.']);
    const { parsed } = await convertPdf(buildPdf([target]));
    const all = texts(parsed);
    assert.ok(all.some(text => /^İkinci Konu→Aynı gün/.test(text)), all.join(' / '));
});

test('a sentence goes on after a semicolon at the end of a full first line, though its two lines stand far apart', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    first.paragraph(80, `${'Davaya ilişkin belgeler ekte sunulmuş olup incelenmesi ve değerlendirilmesi saygıyla talep olunur. '.repeat(8)}`.trim());
    const [start, rest] = ['Örnek taraf ortak giderlerini gerekçe göstermeksizin sunmuştur;', 'deneme şirketi ise ortak alan giderlerini tutanağa bağlamış ve sonra teslim almıştır.'];
    first.text(523 - widthOf(start, 12), 700, start).text(72, 723.5, rest);
    second.paragraph(80, 'Belgelerin incelenmesi talep olunur.');
    const { parsed } = await convertPdf(buildPdf([first, second]));
    assert.ok(texts(parsed).some(text => text.includes('sunmuştur; deneme şirketi')), texts(parsed).join(' / '));
});

test('a label a little lower than its value\'s first line keeps that value, and the next label its own', async () => {
    const target = new PdfPage();
    const [size, start] = [12.5, 190];
    const lines = [];
    // Each line as full as its words allow
    for (const word of 'Örnek belge usulüne uygun biçimde hazırlanmış ve taraflara elden teslim edilmiştir, ayrıca bedeli iki ayrı taksitte ödenmiş ve ödeme örneği dosyaya süresinde sunulmuş, bir örneği de taraflara kargo ile gönderilmiştir.'.split(' ')) {
        const longer = `${lines[lines.length - 1]} ${word}`;
        if (lines.length > 0 && widthOf(longer, size) < 290) lines[lines.length - 1] = longer;
        else lines.push(word);
    }
    lines.splice(-1, 1);
    target.text(72, 127.41, 'KONUSU', { size, font: 'B' });
    lines.forEach((line, i) => target.text(start, 126.67 + i * 15, line, { size }));
    [['ALACAKLI', 'Örnek Kişi'], ['VEKİLİ', 'Av. Deneme Kişi'], ['BORÇLU', 'Örnek Seramik A.Ş.']].forEach(([label, value], i) =>
        target.text(72, 126.67 + lines.length * 15 + 0.7 + i * 15.7, label, { size, font: 'B' }).text(start, 126.67 + lines.length * 15 + 0.7 + i * 15.7, value, { size }));
    const { parsed } = await convertPdf(buildPdf([target]));
    const all = texts(parsed);
    assert.ok(all[0].startsWith('KONUSU→Örnek belge'), all.join(' / '));
    assert.ok(all.includes('ALACAKLI→Örnek Kişi'), all.join(' / '));
});

test('an item\'s second paragraph keeps its lines where the first of them ends a sentence at the edge', async () => {
    const target = new PdfPage();
    const [size, right] = [11, 523];
    const wrapped = (y, lines, x = 98) => lines.forEach((text, i) => {
        // Stretched to the edge, but for the last
        const words = text.split(' ').length - 1;
        const isLast = i === lines.length - 1;
        target.text(x, y + i * 14.5, text, { size, wordSpacing: isLast ? 0 : (right - x - widthOf(text, size)) / words });
    });
    const item = (y, lines) => { target.text(74, y, '-', { size }); wrapped(y, lines); };
    item(90, ['Örnek başvuru sahibi belgelerin asıllarını bütün giderleri üstlenerek dosyaya sunmuş ve', 'ayrıca taraflara birer örneğini göndermiştir.']);
    wrapped(121, ['Ne var ki deneme kişisi belgenin imzasını tek taraflı olarak gündeme getirmiştir.', 'Bunun üzerine örnek heyet anahtarları iş saatleri dışında teslim etmiştir.']);
    item(152, ['Örnek yönetim ile deneme firması arasında bir bedel üzerinden anlaşma sağlanmış,', 'ancak sorumluluk paylaşılmamıştır.']);
    item(183, ['Deneme kişisi onaylı projeye aykırı bölümü sonraki toplantıda düzeltmiş ve buna dair', 'belgeyi dosyaya sunmuştur.']);
    wrapped(214, ['Ne var ki belediye kapıdaki uyarı levhasını usulüne uygun biçimde yenilemiştir.', 'Bunun üzerine örnek taraf kamera kayıtlarını mesai saatleri dışında teslim almıştır.']);
    item(245, ['Örnek sorumlu teklif mektubunu kargo ile göndermiştir.']);
    wrapped(261.5, ['Deneme komisyonu ile taraflar arasında bir bedel üzerinden anlaşma sağlanmış, ancak', 'durum fotoğraflarla ortaya konmuştur.']);
    // Elsewhere on the page, first lines start as far in
    wrapped(310, ['Taraflar belgenin bir örneğini almış ve sonra yapılacak işlemler için birbirine süre']);
    wrapped(324.5, ['tanımıştır. Bu süre içinde yapılan ödemeler dosyaya bildirilmiş, bildirilmeyenler için ayrıca', 'yazı yazılmış ve sonuçları taraflara iletilmiştir. Belgelerin asılları kasada saklanmakta olup', 'istenildiğinde sunulacaktır.'], 56);
    const { parsed } = await convertPdf(buildPdf([target]));
    assert.ok(texts(parsed).some(text => text.includes('getirmiştir. Bunun üzerine')), texts(parsed).join(' / '));
});

test('a sentence goes on with a number the line before had no room for', async () => {
    const size = 11;
    const fits = (x, text, end) => { assert.ok(x + widthOf(text, size) < end && x + widthOf(text, size) > end - 60, `${x + widthOf(text, size)}`); return [x, text]; };
    const page = new PdfPage();
    // Under a first line set in as far as it stops short of the margin, as a heading in the middle is
    const comma = 'Örnek alanda deneme kişisi hisse devrini tek taraflı olarak askıya almış, ayrıca bugün,';
    const inset = (451 - widthOf(comma, size)) / 2;
    lines(page, 80, 13, [[72 + inset, comma], fits(72, '18.2.2025 günü örnek firma arsa payı düzeltmesini gerekli özeni göstererek kayda geç', 523), [72, 'geçirmiştir.']], { size });
    const parsed = await convert(page);
    assert.ok(texts(parsed).some(text => text.includes('bugün, 18.2.2025 günü')), texts(parsed).join(' / '));
});

test('a row\'s last cell at the right doesn\'t go on in the paragraph under the table', async () => {
    const page = new PdfPage();
    const size = 11;
    const rows = [[['Örnek belgenin aslı bugün dosyaya sunulmuş ve deneme heyetine', 'kargo ile gönderilmiştir.'], 'Kısmen'], [['Örnek başvuru sahibi ile encümen arasında bir bedel üzerinden', 'anlaşma sağlanmış, ancak açıklama getirilmemiştir.'], 'Hayır'], [['Deneme heyeti yangın merdiveninin kilidini karşılık almaksızın', 'belgelendirmiştir.'], 'Evet'], [['Site sakinleri gümrük beyannamesini kargo ile teslim etmiştir.'], 'Kısmen']];
    let y = 231;
    page.line(85, y - 15, 524, y - 15);
    rows.forEach(([text, answer], i) => {
        page.fill(85, y - 15, 120, y - 15 + text.length * 13.2 + 10, '0.85 0.89 0.95');
        page.text(100, y, String(i + 1), { size }).text(474, y, answer, { size });
        text.forEach((line, k) => page.text(127, y + k * 13.2, line, { size }));
        y += text.length * 13.2 + 10;
    });
    page.line(85, y - 15, 524, y - 15);
    let above = 40;
    for (const start of ['Birinci', 'İkinci']) above = page.paragraph(above, prose(start, 12), { left: 85, justify: true, right: 524, leading: 28.8 });
    page.text(103, y + 4.4, '%76 oranındaki pay için kefil kapıdaki uyarı levhasını gerekli özeni göstererek');
    page.paragraph(y + 33, prose('Yılın', 40), { left: 85, justify: true, right: 524, leading: 28.8 });
    const parsed = await convert(page);
    assert.ok(!texts(parsed).some(text => /Kısmen.*%76/.test(text)), texts(parsed).join(' / '));
});

test('a line back at the margin right under a first line without room for its word goes on with it', async () => {
    const page = new PdfPage();
    const first = 'Örnek yönetim deneme müellifinin imzasını ilgili birimin dışında aldı.';
    lines(page, 80, 13.8, [[107, first], [72, '"Puantajkayıtlarınınsureti" başlıklı belgeye göre yeni bir tarih belirlenmemiştir.']]);
    assert.ok(107 + widthOf(first, 12) > 440 && 107 + widthOf(first, 12) < 515);
    let y = 125;
    for (const start of ['Birinci', 'İkinci']) y = page.paragraph(y, prose(start, 40), { justify: true, right: 523, leading: 13.8, indent: 35 });
    const parsed = await convert(page);
    assert.ok(texts(parsed)[0].includes('aldı. "Puantaj'), texts(parsed).join(' / '));
});

test('the last word of an item back at the margin is no label of the items around it', async () => {
    const page = new PdfPage();
    const size = 10;
    const item = (y, text) => page.text(118, y, text, { size, wordSpacing: (523 - 118 - widthOf(text, size)) / (text.split(' ').length - 1) });
    let y = 80;
    for (const [mark, next] of [['(3)', '(4)'], ['b)', 'c)'], ['e)', 'f)']]) {
        item(y, `${mark} Taraflar arasındaki yazışmalarda örnek idare belge asıllarını faiziyle birlikte bugün geri`);
        page.text(57, y + 16.5, 'almıştır.', { size });
        page.text(118, y + 33, `${next} Deneme tanığı bedeli her ayın ilk haftasında kabul etmiştir.`, { size });
        y += 49.5;
    }
    page.paragraph(y, prose('Birinci', 40), { left: 57, justify: true, size, leading: 16.5 });
    const parsed = await convert(page);
    assert.equal(texts(parsed).filter(text => text.endsWith('bugün geri almıştır.')).length, 3, texts(parsed).join(' / '));
});

test('a label with its value right after it does not take in the label under it, which a tab parts from its own', async () => {
    const page = new PdfPage();
    page.text(200, 60, 'ÖRNEKKENT 1. İŞ MAHKEMESİNE', { font: 'B' });
    page.text(71, 82, 'Dosya No: 2019/499', { size: 11 });
    [['Vergi No', ': 1234567890'], ['Olay Tarihi', ': 9 Ocak 2020'], ['İlgili Dosya', ': 2018/9505'], ['Alacaklı', ': Örnek Kişi']]
        .forEach(([label, value], i) => page.text(71, 94.7 + i * 17.7, label, { size: 11 }).text(176, 94.7 + i * 17.7, value, { size: 11 }));
    page.paragraph(180, prose('Birinci', 60), { size: 11 });
    const found = texts(await convert(page));
    assert.ok(found.includes('Dosya No: 2019/499') && found.includes('Vergi No→: 1234567890'), found.join(' / '));
});

test('a last page of a quotation and a list keeps their places though one item reaches further than the quotation', async () => {
    const pages = [new PdfPage(), new PdfPage(), new PdfPage()];
    for (const page of pages.slice(0, 2)) {
        let y = 80;
        for (const start of ['Birinci', 'İkinci', 'Üçüncü', 'Dördüncü']) y = page.paragraph(y, prose(start, 50), { left: 57, right: 540, size: 11, leading: 14, indent: 35 }) + 8;
    }
    const [, , last] = pages;
    last.text(75, 80, 'CEZA KOŞULU', { font: 'B', size: 11 });
    let y = last.paragraph(100, prose('Alıntı', 55), { left: 113.6, right: 511.3, justify: true, size: 11, leading: 13 }) + 12;
    last.text(75, y, 'SONUÇ', { font: 'B', size: 11 });
    y += 24;
    for (const mark of ['a)', 'b)', 'c)']) {
        last.text(84, y, mark, { size: 11 });
        y = last.paragraph(y, prose('Örnek', 26, mark === 'b)' ? 5 : 0), { left: 96.8, right: 524, size: 11, leading: 17 }) + 10;
    }
    last.text(92.4, y + 10, prose('Bu', 6), { size: 11 });
    const quote = layoutOf(find(await convert(...pages), 'Alıntı'));
    assert.ok(Math.abs(quote[1] - (113.6 - 57)) <= 2 && Math.abs(quote[3] - (540 - 511.3)) <= 4, quote.join(' '));
});

test('a list whose items stand close does not hide that paragraphs have space between them', async () => {
    const page = new PdfPage();
    const block = { left: 47, right: 532, leading: 15 };
    const [one, two, three] = ['Birinci', 'İkinci', 'Üçüncü'].map((start, i) => prose(start, 44, i * 3));
    let y = page.paragraph(80, one, block) + 8;
    // Its first line ends a sentence a little short of the edge, where the next word had no room
    const first = 'Diğer taraftan devralan ortak depodaki sayım örneği ekte sunulan yazıyla belgelemiş.';
    const end = 47 + widthOf(first, 12);
    assert.ok(end > 515 && end < 524, String(end));
    page.text(47, y, first);
    y = page.paragraph(y + 15, prose('Bu', 40), block) + 8;
    for (const [i, start] of ['Aynı', 'Kayda', 'Ortak'].entries()) {
        page.text(65, y, '-');
        y = page.paragraph(y, prose(start, 13, i * 2), { ...block, left: 83 });
    }
    page.paragraph(page.paragraph(y + 8, two, block) + 8, three, block);
    const parsed = await convert(page);
    const found = texts(parsed);
    assert.ok(found.some(text => text.includes('belgelemiş. Bu')), found.join(' / '));
});

test('a page of little but a list and a quotation set in keeps the margins of the others where lines go on past the quotation', async () => {
    const pages = [new PdfPage(), new PdfPage(), new PdfPage()];
    const [left, right] = [72, 530];
    for (const page of pages.slice(0, 2)) {
        let y = 80;
        for (const start of ['Birinci', 'İkinci', 'Üçüncü', 'Dördüncü', 'Beşinci']) y = page.paragraph(y, prose(start, 50), { left, right }) + 8;
    }
    const [, , last] = pages;
    let y = 80;
    for (const [i, count] of [12, 3, 2, 11, 3, 4].entries()) {
        last.text(106, y, `${String.fromCharCode(97 + i)})`);
        y = last.paragraph(y, prose('Örnek', count, i), { left: 124, right }) + 6;
    }
    y = last.paragraph(y + 8, prose('Alıntı', 40), { left: 112, right: 510, justify: true }) + 8;
    for (const text of ['Satış vaadi örneği', 'Hesap ekstresi', 'Bakım kartı örneği']) y = last.text(106, y, text) && y + 24;
    const quote = layoutOf(find(await convert(...pages), 'Alıntı'));
    assert.ok(Math.abs(quote[1] - 40) <= 2 && Math.abs(quote[3] - (right - 510)) <= 5, quote.join(' '));
});

test('a last page of twelve lines of a quotation, set in as far on both sides, keeps the margins of the others', async () => {
    const pages = [new PdfPage(), new PdfPage(), new PdfPage()];
    const [left, right] = [72, 530];
    for (const page of pages.slice(0, 2)) {
        let y = 80;
        for (const start of ['Birinci', 'İkinci', 'Üçüncü', 'Dördüncü']) y = page.paragraph(y, prose(start, 60), { left, right, justify: true }) + 8;
    }
    let y = pages[2].paragraph(80, prose('Alıntı', 75), { left: 112, right: 490, justify: true }) + 8;
    pages[2].text(114, y, 'Gereğini saygılarımla arz ederim.').text(150, y + 30, 'Av. Örnek Kişi').text(140, y + 46, 'Davacı Vekili Avukat');
    const quote = layoutOf(find(await convert(...pages), 'Alıntı'));
    assert.ok(Math.abs(quote[1] - 40) <= 2 && Math.abs(quote[3] - 40) <= 2, quote.join(' '));
});

test('a sentence that ends an indented first line over a frame is followed as those of the text under it are', async () => {
    const page = new PdfPage();
    const [left, right, indent] = [85, 538, 14];
    const start = (y, title, text) => page.text(left + indent, y, title, { font: 'B' }).text(left + indent + widthOf(title, 12, 'B') + 4, y, text);
    start(100, '1. ZARAR:', 'Örnek sayılı kanunun ilgili maddesi gereğince temerrüt oluştu.');
    page.text(left, 115.8, 'Uzlaştırmacı, örnek tarihte internet sitesindeki yazıyı noter').text(left, 131.6, 'aracılığıyla imzalamıştır.');
    for (const y of [150, 210]) page.line(left, y, right, y);
    for (const x of [left, right]) page.line(x, 150, x, 210);
    page.paragraph(166, prose('Kutu', 20), { left: 91, right: 532, leading: 14.4 });
    let y = 235;
    for (const title of ['2. USUL:', '3. TAZMİNAT:', '4. SÜRE:', '5. TANIM:']) {
        start(y, title, 'Örnek şirket ile diğer taraf arasında yapılan sözleşme uyarınca bu');
        y = page.paragraph(y + 15.8, prose('ödenen', 30), { left, right: 520, leading: 15.8 }) + 6;
    }
    const found = texts(await convert(page));
    assert.ok(found.some(text => text.includes('oluştu. Uzlaştırmacı')), found.join(' / '));
});

test('a line stretched to the edge goes on in the next one, though that stands a little further down', async () => {
    const page = new PdfPage();
    const [left, right, leading] = [72, 524, 15.75];
    let y = 80;
    for (const start of ['Birinci', 'İkinci', 'Üçüncü']) y = page.paragraph(y, prose(start, 40), { left, right, leading, justify: true, indent: 35 }) + 8;
    const first = 'Bu nedenle örnek şirket gecikmiş kira bedelini kısmen imzalamıştır.';
    page.text(left + 35, y, first, { wordSpacing: (right - left - 35 - widthOf(first, 12)) / (first.split(' ').length - 1) });
    y = page.paragraph(y + 18, prose('Uzlaştırmacılardan', 4), { left, right, leading: 18 }) + 8;
    // One more sentence goes on as far down
    y = page.paragraph(y, prose('Eser', 13), { left, right, leading: 18, justify: true, indent: 35 }) + 8;
    page.paragraph(y, prose('Dördüncü', 40), { left, right, leading, justify: true, indent: 35 });
    const found = texts(await convert(page));
    assert.ok(found.some(text => text.includes('imzalamıştır. Uzlaştırmacılardan')), found.join(' / '));
});

test('the entries of a table of contents over a text set in further show the margin', async () => {
    const page = new PdfPage();
    const [left, right, size] = [72, 523, 10];
    const middle = (y, text) => page.text((left + right - widthOf(text, size)) / 2, y, text, { size, font: 'B' });
    middle(80, 'ÖRNEK SÖZLEŞMESİ');
    middle(104, 'İÇİNDEKİLER');
    let y = 130;
    for (const [i, name] of ['Gizlilik', 'Haklar ve Yükümlülükler', 'Beyanlar', 'Görev ve Yetki', 'Genel Hükümler'].entries()) {
        const entry = `${i + 1}. ${name}`;
        const dots = '.'.repeat(Math.floor((right - left - widthOf(`${entry}8`, size)) / widthOf('.', size)));
        page.text(left, y, `${entry}${dots}`, { size }).right(right, y, String(i + 3), { size });
        y += 13;
    }
    y += 10;
    for (let i = 1; i < 14; i++) {
        page.text(79.7, y, `1.${i}`, { size });
        y = page.paragraph(y, prose('Örnek', 26, i), { left: 102, right, size, leading: 13, justify: true }) + 6;
    }
    const parsed = await convert(page);
    assert.ok(Math.abs(parsed.pageSetup.leftMargin - left) <= 1.5, String(parsed.pageSetup.leftMargin));
    assert.equal(find(parsed, 'İÇİNDEKİLER').alignment, 'center');
});

test('a title in the middle shows that uneven text goes as far as its longest line', async () => {
    const page = new PdfPage({ size: [842, 595] });
    const [left, right] = [85, 771];
    const title = 'UZLAŞMA PROTOKOLÜ';
    page.text((left + right - widthOf(title, 13)) / 2, 80, title, { size: 13 });
    // Lines that end where the next, short word had no room, and one much further out than they do
    const words = ['örnek', 've', 'bu', 'da', 'belge', 'ile', 'o', 'gün', 'de', 'taraf'];
    const y = page.paragraph(110, `Deneme ${Array.from({ length: 260 }, (_, i) => words[(i * 7 + Math.floor(i / 9)) % 10]).join(' ')}.`, { left, right: 757 });
    const last = 'Uzun satır burada biter ve belgenin sonunda bir başka cümle daha yer alır ki o da burada sona erer';
    page.text(left, y + 8, last, { wordSpacing: (770.3 - left - widthOf(last, 12)) / (last.split(' ').length - 1) });
    const parsed = await convert(page);
    assert.ok(Math.abs(parsed.pageSetup.rightMargin - (842 - right)) <= 2, String(parsed.pageSetup.rightMargin));
    assert.equal(find(parsed, title).alignment, 'center');
});

test('items on a page of their own stand in from the margin of the text, where their uneven lines can end alike', async () => {
    const words = 'uzlaştırmacıların sözleşmenin ve bilirkişi raporundaki değerlendirme taraflarca kabul edilmediğinden yeniden incelenmesi gerekmiş olup davalının itirazları'.split(' ');
    let state = 2;
    const text = count => `Taraf ${Array.from({ length: count }, () => words[(state = (state * 31 + 17) % 9973) % words.length]).join(' ')}.`;
    const pages = [0, 1].map(() => {
        const page = new PdfPage();
        for (let i = 0, y = 80; i < 9; i++) y = page.paragraph(y, text(28), { left: 56, right: 497 }) + 4;
        return page;
    });
    const page = new PdfPage();
    let y = 80;
    for (let i = 0; i < 10; i++) {
        page.text(84, y, `${i + 1}.`);
        y = page.paragraph(y, text(12 + (i % 3) * 2), { left: 120, right: 502 }) + 4;
    }
    const last = 'Taraf sözleşmenin ve bilirkişi raporunun aslını dosyaya eksiksiz sunmuştur';
    page.text(84, y, '11.').text(120, y, last, { wordSpacing: (516 - 120 - widthOf(last, 12)) / 9 });
    const parsed = await convert(...pages, page);
    const item = find(parsed, '1.');
    assert.ok(Math.abs(item.leftIndent - 64) <= 1.5, String(item.leftIndent));
});

test('the only sentence set in under a table is one paragraph where its lines stand nearer than what follows', async () => {
    const page = new PdfPage();
    const [left, right, size] = [71, 524, 11];
    for (const y of [100, 120, 140]) page.line(left, y, right, y);
    for (const x of [left, 220, right]) page.line(x, 100, x, 140);
    page.text(76, 114, 'Vade', { size }).text(225, 114, '25.01.2021', { size }).text(76, 134, 'Tutar', { size }).text(225, 134, '904,48 TL', { size });
    const first = 'Örnek belge ile tapu kaydı birlikte değerlendirildiğinde temerrüt oluşmuştur.';
    page.text(left + 35, 162, first, { size }).text(left, 181, 'Uzlaştırmacılar sonuçları süresinde almıştır.', { size });
    page.text(left, 208, 'Evet / Hayır', { size }).text(left, 235, 'Adı Soyadı:', { size });
    assert.ok(right - left - 35 - widthOf(first, size) < widthOf(' Uzlaştırmacılar', size));
    const found = texts(await convert(page));
    assert.ok(found.some(text => text.includes('oluşmuştur. Uzlaştırmacılar')), found.join(' / '));
});

test('a paragraph of one line that ends with the number of a note is no start of the next one', async () => {
    const page = new PdfPage();
    const [left, right, size] = [71, 524, 11];
    let y = page.paragraph(80, prose('Birinci', 60), { left, right, size, leading: 13.3 }) + 4;
    const first = 'Örnek kanunun ilgili maddesi gereğince sözleşme bütün taraflar için geçerliliğini korur.';
    assert.ok(right - left - widthOf(first, size) < widthOf(' Uzlaştırmacıların', size));
    page.text(left, y, first, { size }).text(left + widthOf(first, size), y - 4, '2', { size: 7 });
    y = page.paragraph(y + 17.3, 'Uzlaştırmacıların yaptığı keşifte hesap bilirkişisi tapu senedini dürüstlük kuralına aykırı olarak talep etmiştir.', { left, right, size, leading: 13.3 }) + 4;
    page.paragraph(y, prose('Üçüncü', 60), { left, right, size, leading: 13.3 });
    const found = texts(await convert(page));
    assert.ok(found.some(text => text.startsWith('Uzlaştırmacıların')), found.join(' / '));
});

test('a closing sentence at the top of a page is no part of the finished paragraph before it', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    let y = 480;
    for (const start of ['Birinci', 'İkinci', 'Üçüncü']) y = first.paragraph(y, prose(start, 30), { left: 57, right: 556, indent: 35, leading: 13.5, justify: true }) + 10;
    placed(first, [
        [92, 556, 600, 'Örnek kanunun ilgili maddesi uyarınca sorumluluk bu nedenle paylaşılmamıştır. Taşıma'],
        [57, 556, 613.5, 'görevlisi ile emlak danışmanı arasında bedel üzerinden anlaşma sağlanmış, ancak bir başka'],
        [57, 556, 627, 'belge sunulmadığından bu talep süresinde incelenememiş ve dosyaya ayrıca bir yeni'],
        [57, 172, 640.5, 'açıklama getirilmemiştir.'],
        [92, 526, 664, 'Sonuç olarak apartman yönetimi eksiklerini gerekli özeni göstererek düzeltmiştir.']
    ]);
    second.text(92, 67, 'Gereğini saygılarımla arz ederim.').text(163, 97, 'Örnek Kişi').text(402, 97, 'Deneme Kişi');
    const all = texts(await convert(first, second));
    assert.ok(all.includes('Gereğini saygılarımla arz ederim.'), all.join('\n'));
});

test('an item over a page whose first two lines there end level by chance stays one', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    placed(first, [
        [85, 521.4, 632, '5. Örnek kuruluşu belgeyi önceden haber vermeden geri almış ve sonra yeniden'], [107, 257, 648, 'taraflara sunmuştur.'],
        [85, 509, 671,  '6. Zorunluluğu incelemesi, doğmuş yazılı eksik belgeler başvuru yapıldıktan sonra'], [107, 234, 687.6, 'birlikte sunulmuştur.'],
        [85, 304, 703, '7. Sonuçsuz olup yazılı bildirim istenmiştir.'],
        [85, 491, 718, '8. Müvekkil vermiş olduğu depozito bedelini iade istemiştir. Sunulan başvuru'],
        [107, 499, 735, 'depozito bedeli için bilirkişi raporu düzenlenmiş ve başvuru zorunluluğu bu'],
        [107, 518, 752, 'nedenle reddedilmiştir dava belgeleri. Tahsili istenen bedel yazılı verilen konutun']
    ]);
    placed(second, [
        [107, 497.4, 69, 'itirazlarımız fakat depozito bu tutanak için istenmiş nedenle olup tutanak ve'],
        [107, 497, 86, 'belge bulunmaktadır da kalmıştır olup anahtarını, da faiziyle düzenlenmiş'],
        [107, 516.5, 103, 'anahtarını için açma gerekçesiz, için sunulan açma vermiş faiziyle dava. Bedelin'], [107, 217, 120, 'ayrıca bildirilmiştir.'],
        [85, 303, 142, '9. Değerlendirilmemiş bir belge sunulmuştur.']
    ]);
    const all = texts(await convert(first, second));
    assert.ok(all.some(text => /itirazlarımız fakat.*tutanak ve belge bulunmaktadır.*anahtarını için/.test(text)), all.join('\n'));
});

test('a centered text goes on between two lines as long as each other and as the first', async () => {
    const page = new PdfPage();
    page.paragraph(80, prose('Birinci', 60), { justify: true, right: 523 });
    const rows = ['davalı sunduğu istemiyle incelenmiş sunduğu ilişkin açılması bu anlaşılmış', 'incelenmiş açılması davalı bu sözleşmenin bu davalı incelenmiş süresinde',
        'sunduğu ilişkin sunduğu istemiyle süresinde sözleşmenin bu anlaşılmış bu', 'ilişkin alacağın anlaşılmış bu alacağın süresinde anlaşılmış incelenmiş bu',
        'incelenmiş sözleşmenin davalı davalı istemiyle istemiyle alacağın ilişkin', 'istemiyle sözleşmenin ilişkin açılması davalı ilişkin istemiyle'];
    rows.forEach((text, i) => page.centered(320 + i * 14, text));
    page.paragraph(440, prose('İkinci', 60), { justify: true, right: 523 });
    const all = texts(await convert(page));
    assert.ok(all.includes(rows.join(' ')), all.join('\n'));
});

test('a signature whose lines end level away from the text\'s edge keeps the name and what is under it apart', async () => {
    const page = new PdfPage();
    page.text(85, 270, 'TOPLAM', { size: 11 }).text(460, 322, 'Av. Örnek Kişisi', { size: 11, wordSpacing: 3 });
    page.text(460 + widthOf('Av. Örnek Kişisi', 11) + 6 - widthOf('(e-imzalı)', 11), 338, '(e-imzalı)', { size: 11 });
    const all = texts(await convert(page));
    assert.ok(all.includes('Av. Örnek Kişisi') && all.includes('(e-imzalı)'), all.join('\n'));
});

test('a sentence goes on in the next line where only a table standing out past the text shows the edge', async () => {
    const page = new PdfPage();
    page.centered(60, 'ÖRNEK MAHKEMESİNE', { font: 'B' });
    placed(page, [[57, 480, 90, 'Da bu kiracı düzenlenmiş müvekkil fakat sunulan düzenlenmiş sırasında açma sonuçsuz kalmış'], [57, 437, 104.5, 'alacağın. Bilirkişi da müvekkil düzenlenmiş ayrıca teslim reddedilmiştir.']], { size: 11 });
    page.text(57, 125, 'Tutanak konutun teslimine ilişkindir.', { size: 11 });
    page.table([51.6, 285, 538], [150, 172, 194, 216], [['Ad', 'Tutar'], ['Kira', '1.250,00'], ['Aidat', '350,00']]);
    const all = texts(await convert(page));
    assert.ok(all.some(text => text.startsWith('Da bu kiracı') && text.endsWith('reddedilmiştir.')), all.join('\n'));
});

test('labels each beside a value of their own are rows, however close they stand under a line of text', async () => {
    const page = new PdfPage();
    page.centered(58, 'ÖRNEK MAHKEMESİNE', { font: 'B', size: 16 }).text(71, 80, 'Dosya: 2015/3');
    [['OLAY TARİHİ', '23.9.2021'], ['BORÇLUNUN', ''], ['ADRESİ', 'Örnek Mah. Deneme Cad. No: 148'], ['BORÇLULAR', 'Örnek Ticaret A.Ş.']].forEach(([label, value], i) => {
        page.text(71, 107 + i * 17, label, { font: 'B' });
        if (value) page.text(160, 107 + i * 17, value);
    });
    page.text(71, 193, '1. Açıklamalar', { font: 'B' }).paragraph(212, prose('Birinci', 40), { justify: true, right: 523 });
    const all = texts(await convert(page));
    assert.ok(all.includes('OLAY TARİHİ→23.9.2021') && all.includes('BORÇLULAR→Örnek Ticaret A.Ş.'), all.join('\n'));
});

test('a label of two lines stays one between entries further apart, whatever stands over and under the form', async () => {
    const page = new PdfPage();
    page.centered(58, 'ÖRNEK MAHKEMESİNE', { font: 'B', size: 16 }).text(57, 100, 'Dosya: 2021/7');
    [['TALEP TUTARI', 122, ': 31.034,74 TL'], ['İLGİLİ DOSYA', 140, ': 2019/334'], ['BORÇLUNUN', 158, ''], ['ADRESİ', 171, ': Örnek Mah. Deneme Cad. No: 99']].forEach(([label, y, value]) => {
        page.text(57, y, label, { font: 'B' });
        if (value) page.text(149, y, value);
    });
    page.centered(196, '1. Açıklamalar', { font: 'B' }).paragraph(220, prose('Birinci', 40), { justify: true, right: 523 });
    const all = texts(await convert(page));
    assert.ok(all.some(text => /^BORÇLUNUN ADRESİ→: Örnek/.test(text)), all.join('\n'));
});

test('a quotation goes on over a page where only one of its lines is at the foot', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    const y = first.paragraph(640, prose('Birinci', 40), { justify: true, right: 523, leading: 15 });
    justified(first, 143, y + 12, 'Örnek kuruluşu servis raporunu imzalamıştır.', 452);
    justified(second, 143, 86, '"Yönetim üyesi teminat bedelini elden ödememiştir"', 452);
    second.text(143, 100, 'ifadesi dikkate alındığında temerrüt oluşmuştur.').text(72, 135, 'KAYNAKÇA', { font: 'B' });
    second.paragraph(158, prose('Örnekoğlu', 40), { justify: true, right: 523, leading: 15 });
    const all = texts(await convert(first, second));
    assert.ok(all.some(text => text.startsWith('Örnek kuruluşu') && text.endsWith('oluşmuştur.')), all.join('\n'));
});

test('a drawn line and a title in the middle show where uneven text ends, also a little past where most lines had to', () => {
    const { PdfParser } = loadConverter();
    const size = 12;
    const lineAt = (y, x0, x1, first) => ({ y, size, x0, x1, text: 'Örnek', words: [{ text: 'Örnek', x0, x1: x0 + first, gap: 0, chars: [] }, { text: 'metin', x0: x1 - 30, x1, gap: 3, chars: [] }] });
    const title = lineAt(60, 250, 340, 40);
    const body = [500, 512, 524, 505, 518, 510, 526.5, 502].map((x1, i) => lineAt(100 + i * 18, 63.5, x1, 40));
    const parser = new PdfParser();
    parser.edgeAt = line => (line.x0 < 100 && line.x1 < 526 ? { from: line.x1, to: 540, isFlush: false } : null);
    parser.commonEdge = () => ({ from: 524.3, to: 524.4, count: 7 });
    const { right } = parser.measureEdges([[title, ...body]], [], 595, () => [{ from: 63.4, to: 526.5 }]);
    assert.ok(Math.abs(right - 526.5) <= 0.6, String(right));
});
