const { test } = require('node:test');
const assert = require('node:assert/strict');
const { assertOffsetsInBounds } = require('./helpers');
const { PdfPage, buildPdf, convertPdf, widthOf } = require('./helpers/pdf');

// Which lines of a PDF belong together: items and entries that hang, headings and signatures over
// text, columns of values, and lines whose ends or spaces mislead.

const textOf = paragraph => (paragraph.runs || []).map(run => (run.type === 'tab' ? '→' : run.type === 'image' ? '[image]' : run.text)).join('');
const written = parsed => Array.from(parsed.elements).filter(element => element.type === 'paragraph' && textOf(element) !== '');
const texts = parsed => written(parsed).map(textOf);
const find = (parsed, start) => written(parsed).find(paragraph => textOf(paragraph).startsWith(start));
/** Alignment, left and first line indent, to the point */
const layoutOf = paragraph => [paragraph.alignment, ...[paragraph.leftIndent, paragraph.firstLineIndent].map(value => Math.round(value || 0))];

async function convert(...pages) {
    const result = await convertPdf(buildPdf(pages));
    assertOffsetsInBounds(result);
    return result.parsed;
}

const RIGHT = 523;
const BODY = 'Kiracı taşınmazı teslim aldığı tarihten beri aidatları ödememiş ve yapılan uyarılara karşın borcunu kapatmamıştır. ' +
    'Yönetim kurulu bu nedenle icra takibi başlatmış, borçlu ise takibe süresi içinde itiraz etmiştir. İtirazın iptali için bu dava açılmıştır.';

/** A line with its spaces stretched to the right margin, as justified text is */
const justified = (page, x, y, text, { right = RIGHT, ...options } = {}) =>
    page.text(x, y, text, { wordSpacing: (right - x - widthOf(text, 12)) / (text.split(' ').length - 1), ...options });

// ---- Lists and entries ------------------------------------------------------------------------

test('entries of a list of sources that hang without a marker stay whole', async () => {
    const page = new PdfPage();
    const entries = ['KURGUSAL, Örnek Hukuku ve Uygulamadaki Güncel Sorunları Üzerine Bir İnceleme, Hayali Yayınları, Ankara 2019.',
        'ÖRNEKÇİ, Kira Sözleşmelerinde Tahliye Nedenleri ile Yargılama Usulüne İlişkin Notlar, 2. Bası, İzmir 2021.',
        'YERTUTUCU, Kat Mülkiyetinde Aidat Alacağının Takibi ve İtirazın İptali Davaları Hakkında, Bursa 2018.'];
    let y = 100;
    for (const entry of entries) y = page.paragraph(y, entry, { right: RIGHT, hanging: 28, leading: 14 }) + 6;
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed), entries);
    for (const entry of entries) assert.deepEqual(layoutOf(find(parsed, entry.slice(0, 8))).slice(1), [28, -28]);
});

test('items numbered with a digit alone, without full stops, stay apart in justified text', async () => {
    const items = ['Kapıcı anahtarı masaya bırakmış, kimseye haber vermeden ayrılmış ve dönmemiş',
        'Muhtar durumu öğrenince karakola gitmiş, tutanağı görevlilerle birlikte hemen imzalamıştır',
        'Bekçi her gece gelmiş, sayaçları okumuş ve okuduklarını deftere yazmıştır',
        'Komşu esnaf gürültüden yakınmış, bunu iki kez yazıyla belediyeye de bildirmiş ve beklemiştir'];
    const page = new PdfPage();
    page.text(76, 89, 'Tanık anlatımları şöyledir:');
    let y = 105;
    for (const [i, item] of items.entries()) {
        page.text(80, y, String(i + 1));
        y = page.paragraph(y, item, { left: 94, right: 518, leading: 13.5, justify: true });
    }
    page.text(76, y + 2, 'Saygıyla arz ederim.');
    const found = texts(await convert(page)).map(text => text.replace('→', ' '));
    assert.deepEqual(found.slice(1, 5), items.map((item, i) => `${i + 1} ${item}`));
});

test('a paragraph left of a list\'s markers ends the last item, however full its line is', async () => {
    const page = new PdfPage();
    const items = ['Alacağın tahsiline karar verilmesine ve faizin işletilmesine', 'Yargılama gideri ile vekâlet ücretinin karşı tarafa yükletilmesine, davanın kabulüne'];
    items.forEach((item, i) => page.text(90, 100 + i * 14, `${i + 1}.`).text(108, 100 + i * 14, item));
    page.text(72, 128, 'Hukuki nedenler: Borçlar Kanunu ve ilgili öteki kurallar').text(72, 142, 'Saygıyla arz ederim.');
    page.paragraph(170, BODY, { right: RIGHT, leading: 14 });
    const found = texts(await convert(page));
    assert.equal(found[1], `2.→${items[1]}`);
    assert.match(found[2], /^Hukuki nedenler:/);
});

test('definitions that go on at the margin with a capital letter stay whole, also at the end of a page', async () => {
    const page = new PdfPage();
    page.paragraph(90, `${BODY} ${BODY}`, { right: RIGHT, leading: 14, justify: true });
    const items = [['a) Ofis: Hayali Üniversitesinin Örnek Ofisini,'], ['b) Koordinatörlük: Hayali Üniversitesinin Örnek Teknoloji ve Araştırma Ofisi', 'Koordinatörlüğünü,'],
        ['c) Yürütme Kurulu: Hayali Üniversitesinin Örnek Ofisine bağlı olan Yürütme', 'Kurulunu,']];
    let y = 190;
    for (const lines of items) for (const [i, line] of lines.entries()) {
        if (i === 0 && lines.length > 1) justified(page, 107, y, line);
        else page.text(i === 0 ? 107 : 72, y, line);
        y += 14;
    }
    const found = texts(await convert(page));
    for (const lines of items) assert.ok(found.includes(lines.join(' ')), found.join('\n'));
});

test('an item goes on at the margin after a line that ends with the number of an article', async () => {
    const page = new PdfPage();
    let y = page.paragraph(90, `${BODY} ${BODY}`, { right: RIGHT, leading: 14, justify: true });
    const lines = ['a) Yönetmeliğin ilgili bendi uyarınca üyeler, bu yönergenin 4.', 'Maddesi uyarınca hazırladıkları çalışmayı kurula sunar.'];
    justified(page, 107, y, lines[0]);
    page.text(72, y + 14, lines[1]);
    page.paragraph(y + 28, 'b) Kurul, çalışmayı bir ay içinde inceler.', { left: 107, right: RIGHT, leading: 14 });
    assert.ok(texts(await convert(page)).includes(lines.join(' ')));
});

test('a text in another color under a finished sentence that nearly fills its line is a paragraph of its own', async () => {
    const page = new PdfPage();
    let y = 90;
    for (const end of ['açılmıştır.', 'kapatılmıştır.', 'uzatılmıştır.']) y = page.paragraph(y, `Yönetim kurulu bu nedenle icra takibi başlatmış, borçlu ise takibe süresi içinde itiraz etmiş ve dosya ${end}`, { right: RIGHT, leading: 14, justify: true }) + 8;
    // (Its first line reaches the edge with ordinary spaces)
    page.text(75, y, 'Başvurucular, bedeli ödenmeden taşınmazlarının el değiştirmesinden ve ardından');
    page.text(72, y + 14, 'idare mahkemesine yeterince hızlı biçimde ulaşamadıklarından yakınmaktadır.');
    page.text(72, y + 28, 'Başvuru, süresinde yapılmadığından kabul edilemez bulunmuştur.', { color: '0 0.4 0.7' });
    const found = texts(await convert(page));
    assert.ok(found.includes('Başvuru, süresinde yapılmadığından kabul edilemez bulunmuştur.'), found.join('\n'));
});

test('a line that begins with a number, an empty line below another, starts a paragraph', async () => {
    const page = new PdfPage();
    page.paragraph(90, `${BODY} ${BODY}`, { right: RIGHT, leading: 14, justify: true });
    justified(page, 72, 200, 'Defterlerin zamanında ve eksiksiz olarak tutulması ve saklanması,');
    page.paragraph(229, '1136 sayılı Kanun gereğince ivedilikle karar verilmesi zorunluluğuna uyulması ve kararın ilgililere bildirilmesi.', { right: RIGHT, leading: 14, justify: true });
    const found = texts(await convert(page));
    assert.ok(found.some(text => text.startsWith('1136 sayılı')), found.join('\n'));
});

test('an item as far from the right edge as its number is from the left isn\'t centered', async () => {
    const page = new PdfPage();
    let y = page.paragraph(80, BODY, { left: 76, right: 518, leading: 18 }) + 6;
    for (const [i, item] of ['Taşınmazın boşaltıldığı güne kadar işleyen kira bedelinin, her ayın son gününden başlayacak faiziyle alınmasına,',
        'Kanal taşmasından doğan zararın bilirkişice belirlenmesine ve belirlenecek tutarın davalıya ödettirilmesine,'].entries()) {
        y = page.paragraph(y, `${i + 1}. ${item}`, { left: 100, right: 518, hanging: 12, leading: 18 }) + 6;
    }
    // As far from the right edge as its number is from the left
    const last = '3. Yargılama gideri ile vekâlet ücretinin davalıya yükletilmesine karar';
    page.text(100, y, last, { wordSpacing: (394 - widthOf(last, 12)) / (last.split(' ').length - 1) });
    page.text(76, y + 24, 'Ekler: Kira sözleşmesi, keşif görüntüleri');
    assert.notEqual(find(await convert(page), '3.').alignment, 'center');
});

// ---- Headings, signatures and rows ------------------------------------------------------------

test('a numbered bold heading that nearly fills its line isn\'t part of the text under it', async () => {
    for (const number of ['4.', 'IV.', 'B)']) {
        const page = new PdfPage();
        const heading = 'ÇATI ONARIMINDAN DOĞAN İŞLERİN SIRASI VE BEDELLERİ GÜNÜ';
        let y = page.paragraph(80, BODY, { right: RIGHT, justify: true, leading: 15.5 }) + 15;
        page.text(72, y, number, { font: 'B' }).text(96, y, heading, { font: 'B' });
        y = page.paragraph(y + 15.5, `Merdivenlerdeki-malzemelerin taşınması için ${BODY}`, { right: RIGHT, justify: true, leading: 15.5 });
        page.paragraph(y + 8, BODY, { right: RIGHT, justify: true, leading: 15.5 });
        const found = texts(await convert(page)).map(text => text.replace('→', ' '));
        assert.equal(found[1], `${number} ${heading}`);
        assert.match(found[2], /^Merdivenlerdeki/);
    }
});

test('a line set to the right and a wide centered heading right under it are two paragraphs', async () => {
    const page = new PdfPage();
    const heading = 'ÇAYIRÖNÜ 8. ASLİYE HUKUK MAHKEMESİ SAYIN HÂKİMLİĞİNE';
    page.right(524, 127.5, 'Duruşma talebimiz bulunmaktadır.', { font: 'B', size: 11 });
    page.text((594.6 - widthOf(heading, 11)) / 2, 143.2, heading, { font: 'B', size: 11 });
    page.text(70.5, 167.2, 'Vekili', { size: 11 }).text(167.8, 167.2, 'Av. Örnek Kişi', { size: 11 });
    page.text(70.5, 180, 'Dava Tarihi', { size: 11 }).text(167.8, 180, '9 Kasım 2022', { size: 11 });
    page.paragraph(210, BODY, { left: 70.5, right: 524, size: 11, leading: 15.7 });
    const [first, second] = written(await convert(page));
    assert.deepEqual([textOf(first), first.alignment], ['Duruşma talebimiz bulunmaktadır.', 'right']);
    assert.deepEqual([textOf(second), second.alignment], [heading, 'center']);
});

test('a text at the margin right under a row of names isn\'t part of the row', async () => {
    const page = new PdfPage();
    const y = page.paragraph(80, BODY, { right: RIGHT, justify: true, leading: 18 });
    const row = (at, names, font) => names.forEach((name, i) => page.text(145 + i * 152 - widthOf(name, 12) / 2, at, name, { font }));
    row(y + 6, ['KİRACI', 'KEFİL', 'YÜKLENİCİ'], 'B');
    row(y + 20, ['Zehra Örnekçi', 'Nurgül Yertutanoğlu', 'İlknur Hayalioğlu']);
    page.text(72, y + 38, 'EKLER', { font: 'B' });
    page.text(72, y + 58, '(1)').text(100, y + 58, 'Tapu kaydı (aslı gibidir);').text(72, y + 80, '(2)').text(100, y + 80, 'Keşif tutanağı.');
    const found = texts(await convert(page));
    assert.deepEqual(found.slice(2, 4), ['Zehra Örnekçi→Nurgül Yertutanoğlu→İlknur Hayalioğlu', 'EKLER']);
});

test('names spread over a line stay in columns where a table or a page end leaves the line alone', async () => {
    const page = new PdfPage();
    const y = page.paragraph(80, BODY, { right: RIGHT, justify: true, leading: 14 });
    page.table([72, 200, 330, RIGHT], [y, y + 22], [['Bir', 'İki', 'Üç']]);
    const names = ['Hazırlayan', 'Denetleyen', 'Onaylayan'];
    [72, 270, RIGHT - widthOf(names[2], 12)].forEach((x, i) => page.text(x, y + 50, names[i]));
    page.table([72, 200, 330, RIGHT], [y + 70, y + 92], [['Dört', 'Beş', 'Altı']]);
    assert.equal(texts(await convert(page)).at(-1), 'Hazırlayan→Denetleyen→Onaylayan');
});

// ---- Labels and values ------------------------------------------------------------------------

test('a word of justified text that stands where values do elsewhere keeps its place', async () => {
    const page = new PdfPage();
    const line = 'Tanık dinlenmelidir. Matbaanın bastığı broşürlerin yaklaşık üçte biri renk';
    // The values of the rows above stand where a word of the text starts
    const gap = 3 + (RIGHT - 72 - widthOf(line, 12)) / (line.split(' ').length - 1);
    const x = 72 + widthOf('Tanıkdinlenmelidir.Matbaanınbastığı', 12) + gap * 4;
    for (const [i, [label, date, amount]] of [['Harç', '12.03.2021', '1.250,00 TL'], ['Tebligat', '14.03.2021', '310,50 TL']].entries()) {
        page.text(72, 82 + i * 17, label).text(x, 82 + i * 17, date).right(RIGHT, 82 + i * 17, amount);
    }
    justified(page, 72, 128, line);
    page.text(72, 142, 'kayması yüzünden ayıklanmıştır.');
    const found = texts(await convert(page));
    assert.deepEqual(found, ['Harç→12.03.2021→1.250,00 TL', 'Tebligat→14.03.2021→310,50 TL', `${line} kayması yüzünden ayıklanmıştır.`]);
});

test('the justified value of a label in a column is one paragraph without tabs, and ends before the text at the margin', async () => {
    const page = new PdfPage();
    const y = page.paragraph(80, BODY, { right: RIGHT, justify: true, leading: 14 });
    const values = [['KONU', 'Yönetim kurulunun görevlendirdiği sorumlunun düzenlediği tutanakların geçersizliğinin saptanması istemidir.'],
        ['AÇIKLAMA', 'Taşınmazların değerlendirilmesinde uygulanacak ölçütlerin belirlenmesi, bilirkişi incelemesinin tamamlanması ve sonuçlarının taraflara bildirilmesi gerekmektedir.']];
    let at = y + 14;
    for (const [label, value] of values) {
        page.text(72, at, label, { font: 'B' }).text(222, at, ':');
        at = page.paragraph(at, value, { left: 290, right: 510, justify: true, leading: 14 });
    }
    page.paragraph(at, BODY, { right: RIGHT, justify: true, leading: 14 });
    const found = texts(await convert(page));
    assert.deepEqual(found.slice(1, 3), values.map(([label, value]) => `${label}→:→${value}`));
    assert.equal(found[3], BODY);
});

test('a justified sentence with tabs in its first line goes on in the next', async () => {
    const page = new PdfPage();
    page.paragraph(80, BODY, { right: RIGHT, justify: true, leading: 14 });
    page.text(72, 150, 'Dava değeri olan').text(214, 150, '125.000 TL');
    justified(page, 327, 150, 'üzerinden harç yatırılmıştır; Poliçe');
    page.paragraph(164, `kapsamında kalan zarar tutarı tartışmalıdır. ${BODY}`, { right: RIGHT, justify: true, leading: 14 });
    const found = texts(await convert(page));
    assert.match(found[1], /^Dava değeri olan→125\.000 TL→üzerinden harç yatırılmıştır; Poliçe kapsamında kalan/);
});

// ---- Distances between lines ------------------------------------------------------------------

test('an item whose first line ends in an open parenthesis goes on, though it stops short of the margin', async () => {
    const page = new PdfPage();
    let y = page.paragraph(90, `${BODY} ${BODY}`, { right: RIGHT, leading: 14, justify: true });
    // As lines of an amended clause, which end a little before the margin of the others
    const lines = ['(Değişiklik: 05.03.2019 tarihli toplantıda oybirliğiyle alınan 294', 'No.lu karar) Üç aylık aidatını ödemeyen üyeler yazıyla uyarılır ve kendilerine',
        'borçlarını kapatmaları için bir hafta süre verilir; bu süre ayrıca uzatılmaz ve'];
    const start = RIGHT - 4.5 - widthOf(lines[0], 12);
    page.text(start - 21, y, '(6)').text(start, y, lines[0]);
    for (const [i, line] of lines.slice(1).entries()) page.text(72, y + 14 * (i + 1), line, { wordSpacing: (RIGHT - 8.5 - 72 - widthOf(line, 12)) / (line.split(' ').length - 1) });
    page.text(72, y + 42, 'yenilenmez.');
    page.paragraph(y + 56, `${BODY} ${BODY}`, { right: RIGHT, leading: 14, justify: true });
    const found = texts(await convert(page)).map(text => text.replace('→', ' '));
    assert.ok(found.includes(`(6) ${lines.join(' ')} yenilenmez.`), found.join('\n'));
});

test('questions and answers of one full line each, with space between them, stay apart', async () => {
    const page = new PdfPage();
    const lines = ['Soru: Kooperatif defterinde üyelik aidatına ilişkin kayıt yer almamaktadır.', 'Cevap: Noter huzurunda yapılan sayımda böyle bir kayda rastlanmamıştır.',
        'Soru: Tutanağın hangi tarihte ve kimler tarafından imzalandığı belirsizdir.', 'Cevap: Tutanak aynı gün iki tanık ile site yöneticisince imzalanmıştır.'];
    lines.forEach((line, i) => page.text(72, 100 + i * 20, line));
    page.paragraph(200, BODY, { right: RIGHT, leading: 14 });
    assert.deepEqual(texts(await convert(page)).slice(0, 4), lines);
});

test('a line that ends a sentence stays in its paragraph where other paragraphs have space between them', async () => {
    const page = new PdfPage();
    let y = page.paragraph(80, BODY, { right: RIGHT, justify: true, leading: 14 }) + 6;
    y = page.paragraph(y, BODY, { right: RIGHT, justify: true, leading: 14 }) + 6;
    page.text(72, y, 'Soru: Hayvan hastanesinin bakım ücreti gün başına 350,00 TL olmuştur.').text(72, y + 14, 'Kooperatifin bastığı broşürlerin üçte biri ayıklanmıştır.');
    y = page.paragraph(y + 34, BODY, { right: RIGHT, justify: true, leading: 14 });
    assert.equal(texts(await convert(page))[2], 'Soru: Hayvan hastanesinin bakım ücreti gün başına 350,00 TL olmuştur. Kooperatifin bastığı broşürlerin üçte biri ayıklanmıştır.');
});

test('a sentence set at one and a half lines goes on with a number at the start of its second line', async () => {
    const page = new PdfPage();
    page.text(106.4, 81.2, 'Barınaktaki elektrik sayacının iki yıl boyunca okunmadığı, dağıtım şirketinin 6 Ocak', { size: 11, wordSpacing: 0.1 });
    page.text(71, 100.1, '2022 tarihli cevabıyla ortaya çıkmıştır.', { size: 11 });
    const [first, ...others] = written(await convert(page));
    assert.equal(others.length, 0);
    assert.match(textOf(first), /şirketinin 6 Ocak 2022 tarihli/);
    assert.equal(Math.round(first.firstLineIndent), 35);
});

// ---- Edges ------------------------------------------------------------------------------------

/** Lines of a justified text; those of `ends` end `over` points past the edge */
function setLines(page, { left = 72, right, y, lines, ends, over }) {
    lines.forEach((line, i) => {
        const edge = right + (ends(line, i) ? over : 0);
        justified(page, left, y + i * 14, line, { right: i === lines.length - 1 ? left + widthOf(line, 12) : edge });
    });
}
const HANGING = ['Kiracı taşınmazı teslim aldığı tarihten beri aidatları ödememiş', 've yapılan uyarılara karşın borcunu bugüne dek kapatmamıştır.',
    'Yönetim kurulu bu nedenle borçluya karşı icra takibi başlatmış,', 'borçlu ise takibe süresi içinde itiraz ederek takibi durdurmuş',
    'olduğundan itirazın iptali istemiyle işbu davanın açılması bize', 'zorunlu olmuş ve dilekçemiz ekinde sunulan belgeler toplanmış',
    'bulunmaktadır.'];

test('rows that begin with a number and have a place to choose at their end stay apart, however far they stand from each other', async () => {
    const page = new PdfPage();
    let y = page.paragraph(90, `${BODY} ${BODY}`, { right: RIGHT, leading: 14, justify: true }) + 14;
    const rows = [['3 aylık aidat hesabımın dökümünü istiyorum'], ['12 ortak alana ait bakım sözleşmesinin bana', 'gönderilmesini istiyorum'],
        ['5 yönetim kurulu kararının birer örneğinin', 'adresime ulaştırılmasını talep ediyorum'], ['2 toplantının tutanaklarını görmek istiyorum']];
    for (const lines of rows) {
        for (const [i, line] of lines.entries()) page.text(72, y + i * 14, line);
        y += (lines.length - 1) * 14;
        page.text(RIGHT - 8 - widthOf('------------', 12), y, '------------');
        y += 28;
    }
    page.paragraph(y, BODY, { right: RIGHT, leading: 14, justify: true });
    const found = texts(await convert(page));
    for (const lines of rows) assert.ok(found.includes(`${lines.join(' ')}→------------`), found.join('\n'));
});

test('full stops that hang over the edge don\'t move it', async () => {
    const page = new PdfPage();
    for (const y of [100, 220]) setLines(page, { right: 470, y, lines: HANGING, ends: line => /[.,]$/.test(line), over: 2.4 });
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed), [HANGING.join(' '), HANGING.join(' ')]);
    assert.deepEqual(written(parsed).map(({ alignment, rightIndent }) => [alignment, rightIndent || 0]), [['justify', 0], ['justify', 0]]);
    assert.ok(Math.abs(parsed.pageSetup.rightMargin - 125.3) < 1, String(parsed.pageSetup.rightMargin));
});

test('full stops that hang over the edge of a column part no words with tabs', async () => {
    const page = new PdfPage();
    const text = 'Kiracı taşınmazı teslim aldığı tarihten beri aidatları ödememiş ve uyarılara karşın borcunu kapatmamıştır. Yönetim kurulunun görevlendirdiği sorumlunun düzenlediği tutanakların ' +
        'geçersizliğinin saptanması gerekir. Taşınmazların değerlendirilmesinde uygulanacak ölçütlerin belirlenmesi, bilirkişi incelemesinin tamamlanması ve sonuçlarının taraflara bildirilmesi zorunludur.';
    for (const [left, right] of [[62, 288], [307, 533]]) {
        let [y, line] = [100, []];
        for (const word of text.split(' ')) {
            if (widthOf([...line, word].join(' '), 12) > right - left) {
                justified(page, left, y, line.join(' '), { right: right + (/[.,]$/.test(line.at(-1)) ? 2.4 : 0) });
                y += 14;
                line = [];
            }
            line.push(word);
        }
        page.text(left, y, line.join(' '));
    }
    assert.deepEqual(texts(await convert(page)), [text, text]);
});

test('a few lines that run out of a justified text don\'t set its margin', async () => {
    const page = new PdfPage();
    setLines(page, { right: 470, y: 100, lines: HANGING, ends: (line, i) => i === 3, over: 14 });
    setLines(page, { right: 470, y: 220, lines: HANGING, ends: (line, i) => i === 1, over: 9 });
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed), [HANGING.join(' '), HANGING.join(' ')]);
    assert.deepEqual(written(parsed).map(({ alignment, rightIndent }) => [alignment, rightIndent || 0]), [['justify', 0], ['justify', 0]]);
    assert.ok(Math.abs(parsed.pageSetup.rightMargin - 125.3) < 1, String(parsed.pageSetup.rightMargin));
});

// ---- Blanks and spaces ------------------------------------------------------------------------

test('underlined spaces to fill in keep their width in a justified line', async () => {
    const page = new PdfPage();
    page.paragraph(80, BODY, { right: RIGHT, justify: true, leading: 14 });
    let x = 72;
    const put = (text, isBlank) => {
        page.text(x, 160, text);
        if (isBlank) page.line(x, 161.5, x + widthOf(text, 12), 161.5);
        x += widthOf(text, 12);
    };
    for (const word of ['Belge', 'tarihinde ve', 'saatinde elden teslim alınmış ve']) {
        put(word);
        if (!word.startsWith('saatinde')) put(' '.repeat(16), true);
    }
    page.text(x + 4, 160, 'taraflarca'.padEnd(Math.round((RIGHT - x - 4) / 6), 'a'));
    page.paragraph(174, `imzalanmıştır. ${BODY}`, { right: RIGHT, justify: true, leading: 14 });
    const [, second] = texts(await convert(page));
    assert.match(second, /^Belge[ _]{14,18}tarihinde ve[ _]{14,18}saatinde/);
});

test('spaces left out in some places only, a little under the usual width, are spaces', async () => {
    const page = new PdfPage();
    page.paragraph(140, BODY, { right: RIGHT, leading: 14 });
    // Drawn spaces between most words, and gaps of 0.173 em without one
    let x = 72;
    for (const part of ['MADDE', '7-(Ek: 5 Mart tarihli ve', '39 sayılı Yönetim', 'toplantısında alınan karar)', 'yürürlüktedir']) {
        page.text(x, 100, part);
        x += widthOf(part, 12) + 12 * (/^(?:39|MADDE)/.test(part) ? 0.173 : 0.19);
    }
    assert.equal(texts(await convert(page))[0], 'MADDE 7-(Ek: 5 Mart tarihli ve 39 sayılı Yönetim toplantısında alınan karar) yürürlüktedir');
});

test('two bold rows of columns in a frame stay two lines', async () => {
    const page = new PdfPage();
    page.paragraph(90, BODY, { right: RIGHT, leading: 14, justify: true });
    for (const y of [150, 189]) page.line(72, y, RIGHT, y, 0.75);
    for (const x of [72, RIGHT]) page.line(x, 150, x, 189, 0.75);
    page.text(121, 165, 'Ay', { font: 'B' }).text(255, 165, 'Kira Bedeli (TL)', { font: 'B' }).text(456, 165, 'Fark', { font: 'B' });
    page.text(221, 184, 'Ödenen', { font: 'B' }).text(329, 184, 'Ödenecek', { font: 'B' });
    const parsed = await convert(page);
    const cells = Array.from(parsed.elements).filter(({ type }) => type === 'table').flatMap(({ rows }) => Array.from(rows)).flatMap(({ cells }) => Array.from(cells));
    assert.deepEqual(cells.flatMap(({ paragraphs }) => Array.from(paragraphs).map(textOf)), ['Ay→Kira Bedeli (TL)→Fark', 'Ödenen→Ödenecek']);
});

test('the only numbered paragraph with an indented first line goes on at the margin after a finished sentence', async () => {
    const page = new PdfPage();
    page.paragraph(90, `${BODY} ${BODY}`, { right: RIGHT, leading: 14, justify: true });
    const lines = ['1. Davalı şirket kira bedelini noter aracılığıyla teslim etmiştir.', 'Bilirkişi bu bedeli yazılı onay alınmadan incelemiştir. Tanık da görevini yapmıştır.'];
    justified(page, 107, 200, lines[0]);
    page.text(72, 214, lines[1]);
    page.paragraph(234, BODY, { right: RIGHT, leading: 14, justify: true });
    const found = texts(await convert(page));
    assert.ok(found.includes(lines.join(' ')), found.join('\n'));
});

test('a centered title that nearly fills its line, or takes two, isn\'t part of the full line under it', async () => {
    const page = new PdfPage();
    const centered = (y, text) => page.text((595 - widthOf(text, 12)) / 2, y, text, { font: 'B' });
    let y = page.paragraph(80, BODY, { right: RIGHT, justify: true, leading: 14 }) + 10;
    const titles = [['TAŞINMAZIN BOŞALTILMASI VE KİRA BEDELİNİN FAİZİYLE ÖDENMESİNE İLİŞKİN İSTEK'],
        ['TAŞINMAZIN BOŞALTILMASI VE KİRA BEDELİNİN FAİZİYLE ÖDENMESİNE İLİŞKİN İSTEK', 'HAKKINDAKİ AÇIKLAMALARIMIZ VE DAYANDIĞIMIZ BELGELERİN TÜMÜNÜN LİSTESİ']];
    const first = 'Taşınmazların-boşaltılması için gönderilen yazı karşı tarafa ulaşmış ve süresi';
    for (const title of titles) {
        for (const line of title) {
            centered(y, line);
            y += 14;
        }
        justified(page, 72, y, first);
        page.text(72, y + 14, 'içinde yanıtlanmamıştır.');
        y += 38;
    }
    const found = texts(await convert(page));
    for (const title of titles) assert.ok(found.includes(title.join(' ')), found.join('\n'));
    assert.equal(found.filter(text => text === `${first} içinde yanıtlanmamıştır.`).length, 2);
});

test('an entry goes on in a hanging line after "2." or with it', async () => {
    const page = new PdfPage();
    const entries = [['ÖRNEKÇİ, Kira Sözleşmelerinde Tahliye Nedenleri ile Yargılama Usulüne İlişkin Not, 2.', 'Bası, İzmir 2021.'],
        ['KURGUSAL, Örnek Hukuku ve Uygulamadaki Güncel Sorunları Üzerine Bir İnceleme Yazısı,', '3. Bası, Ankara 2019.'],
        ['YERTUTUCU, Kat Mülkiyetinde Aidat Alacağının Takibi ve İtirazın İptali Davaları, Ankara,', 'Hayali Yayınları 2018.']];
    let y = page.paragraph(80, BODY, { right: RIGHT, justify: true, leading: 14 }) + 6;
    for (const [first, second] of entries) {
        justified(page, 72, y, first);
        page.text(100, y + 14, second);
        y += 32;
    }
    page.paragraph(y, BODY, { right: RIGHT, justify: true, leading: 14 });
    const found = texts(await convert(page));
    for (const entry of entries) assert.ok(found.includes(entry.join(' ')), found.join('\n'));
});

test('a clause and a label in bold start a paragraph after a full line, but not after one that wrapped', async () => {
    const full = 'Tanık, kira bedelinin ödendiğini ve anahtarın teslim edildiğini açıklamıştır.';
    for (const start of ['MADDE 5 -', 'Cevap:']) {
        for (const isWrapped of [false, true]) {
            const page = new PdfPage();
            let y = page.paragraph(80, `${BODY} ${BODY}`, { right: RIGHT, justify: true, leading: 14 });
            if (isWrapped) justified(page, 72, y, 'Tanık, kira bedelinin ödendiğini ve anahtarı teslim ettiğini söylemiştir.');
            else page.text(RIGHT - widthOf(full, 12), y, full);
            y += 14;
            page.text(72, y, start, { font: 'B' }).text(72 + widthOf(start, 12) + 9, y, 'Kiracı bu bedeli süresi içinde ödemiştir.');
            page.paragraph(y + 28, BODY, { right: RIGHT, justify: true, leading: 14 });
            assert.equal(texts(await convert(page)).some(text => text.startsWith(start)), !isWrapped, `${start} ${isWrapped}`);
        }
    }
});

test('an ordinal at the start of a wrapped line isn\'t the next item of the list', async () => {
    const page = new PdfPage();
    const items = ['1. Kiracı bedeli ödememiştir.', ['2. Yönetim kurulu ihtarnameyi kiracıya göndermiş ve bunun için Örnekköy', '3. Noterliğinde düzenlenen belge sunulmuştur.'], '3. Tanık dinlenmelidir.'];
    page.paragraph(80, BODY, { right: RIGHT, justify: true, leading: 14 });
    page.text(72, 140, items[0]);
    justified(page, 72, 154, items[1][0]);
    page.text(72, 168, items[1][1]).text(72, 182, items[2]);
    page.paragraph(202, BODY, { right: RIGHT, justify: true, leading: 14 });
    assert.deepEqual(texts(await convert(page)).slice(1, 4), [items[0], items[1].join(' '), items[2]]);
});

test('a line set flush left in a justified text goes on with a name in a line that reaches the edge', async () => {
    const page = new PdfPage();
    let y = page.paragraph(80, `${BODY} ${BODY}`, { right: RIGHT, justify: true, leading: 14 });
    const last = 'Sigorta-kuruluşu raporu incelemiş ve ödenecek tutarı yazılı olarak bildirmiştir';
    // Under an item's text, and after the start of another sentence
    page.text(72, y, '4.').text(90, y, 'Site yönetimi yazılı onayı noter aracılığıyla istemiş ve dün Örnekköy');
    justified(page, 90, y + 14, last);
    page.text(90, y + 28, 've bu süre geçmiştir.');
    page.text(72, y + 42, 'Kiracı bedeli noter aracılığıyla ödemiş ve kanıtlamıştır. Görevli bilirkişi');
    justified(page, 72, y + 56, last);
    page.text(72, y + 70, 've bu süre geçmiştir.');
    page.paragraph(y + 84, BODY, { right: RIGHT, justify: true, leading: 14 });
    const found = texts(await convert(page));
    assert.equal(found.length, 4, found.join('\n'));
    assert.match(found[1], /Örnekköy Sigorta-kuruluşu/);
    assert.match(found[2], /bilirkişi Sigorta-kuruluşu/);
});

test('the lines of a narrow justified value, of two words each, are one paragraph without tabs', async () => {
    const page = new PdfPage();
    const lines = ['Kooperatif yönetim kurulunun', 'görevlendirdiği sorumlunun', 'düzenlediği tutanakların', 'geçersizliğinin saptanması', 'istemi'];
    page.text(70, 100, 'KONU', { font: 'B' }).text(190, 100, ':');
    lines.forEach((line, i) => (i < 4 ? justified(page, 210, 100 + i * 15, line, { right: 366 }) : page.text(210, 100 + i * 15, line)));
    page.paragraph(185, BODY, { left: 70, right: 525, justify: true, leading: 15 });
    assert.deepEqual(texts(await convert(page)), [`KONU→:→${lines.join(' ')}`, BODY]);
});

test('a bold heading at the margin right under names at the margin isn\'t part of their row', async () => {
    const page = new PdfPage();
    page.paragraph(80, BODY, { right: RIGHT, justify: true, leading: 14 });
    const names = [['KİRACI', 'KEFİL', 'KİRAYA VEREN'], ['Defne Örnek', 'Sinan Deneme', 'Yonca Karanfil Misaloğlu']];
    names.forEach((row, i) => row.forEach((name, k) => page.text([72, 210, 360][k], 150 + i * 14, name, { font: i === 0 ? 'B' : 'T' })));
    page.text(72, 178, 'EKLER:', { font: 'B' });
    page.paragraph(192, BODY, { right: RIGHT, justify: true, leading: 14 });
    assert.deepEqual(texts(await convert(page)).slice(1, 4), [...names.map(row => row.join('→')), 'EKLER:']);
});

test('an address goes on in a line with "No:8", which is no label in bold', async () => {
    const page = new PdfPage();
    page.table([72, 200, 330, 520], [100, 142, 164], [['Kiracı', '', 'Bedel'], ['Aidat', 'Şubat ayı', '310,50']]);
    page.text(205, 114, 'Örnekköy Hayaliyetler Mah.').text(205, 128, 'Alemdar Cad. No:8 Ada 5');
    page.paragraph(200, BODY, { right: RIGHT, justify: true, leading: 14 });
    const { elements } = await convert(page);
    const cells = Array.from(elements).filter(({ type }) => type === 'table').flatMap(({ rows }) => Array.from(rows[0].cells));
    assert.deepEqual(Array.from(cells[1].paragraphs).map(textOf), ['Örnekköy Hayaliyetler Mah. Alemdar Cad. No:8 Ada 5']);
});

test('items of several levels stay apart, though line breaks stretched the lines over them', async () => {
    const page = new PdfPage();
    const items = ['7.1.3. Cihazların yedek parça dahil bakım ve onarım giderleri,', '7.1.4. Cihazların merkeze ve müdürlüklere teslimine ilişkin giderler,', '7.1.5. Cihazların kayıt ve tesciline ilişkin tüm giderler,'];
    let y = page.paragraph(80, `${BODY} ${BODY}`, { right: RIGHT, justify: true, leading: 14 });
    for (const item of items) {
        justified(page, 72, y, item);
        y += 14;
    }
    page.paragraph(y + 14, BODY, { right: RIGHT, justify: true, leading: 14 });
    assert.deepEqual(texts(await convert(page)).slice(1, 4), items);
});
