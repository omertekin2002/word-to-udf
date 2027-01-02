const { test } = require('node:test');
const assert = require('node:assert/strict');
const { PdfPage, buildPdf, convertPdf, widthOf } = require('./helpers/pdf');
const { loadConverter } = require('./helpers');

// Columns as programs draw them, each to its foot before the next: every sentence stays whole, and the
// texts come in the order they are read in, whatever stands in, over, between and under the columns

const textOf = paragraph => paragraph.runs.map(run => (run.type === 'tab' ? '→' : run.type === 'image' ? '[image]' : run.text)).join('');
/** The texts of some elements in order, those in cells too, empty lines left out */
const texts = elements => Array.from(elements || []).flatMap(element => {
    if (element.type === 'pageBreak') return [];
    if (element.type !== 'table') return [textOf(element)];
    return Array.from(element.rows).flatMap(row => Array.from(row.cells).flatMap(cell => texts(cell.blocks || cell.paragraphs)));
}).filter(text => text !== '');
const tablesOf = elements => Array.from(elements).filter(({ type }) => type === 'table');
const codes = parsed => Array.from(parsed.findings, ({ code }) => code);
const convert = async pages => (await convertPdf(buildPdf([].concat(pages)))).parsed;
const lettersOf = text => text.replace(/[^\p{L}\p{N}]/gu, '');

const WORDS = ('dava sözleşme taraf ödeme fesih ihtar belge tanık rapor karar kayıt teslim kusur zarar bedel süre talep cevap delil ortak ' +
    'şirket vekil madde hüküm kurul genel').split(' ');

/** Numbers from 0 to 1 that are the same on every run */
function randomFrom(seed) {
    let state = seed * 7919 + 17;
    return () => ((state = (state * 48271) % 2147483647) / 2147483647);
}

/** Sentences and what stands around them, drawn in reading order and noted down */
class Layout {
    constructor(seed) {
        this.random = randomFrom(seed);
        this.page = new PdfPage();
        this.pages = [this.page];
        this.items = [];
        this.count = 0;
    }

    pick(from, to) {
        return from + Math.floor(this.random() * (to - from + 1));
    }

    /** A sentence with a name of its own */
    sentence(count) {
        this.count++;
        return [`Metin${this.count}`, ...Array.from({ length: count }, () => WORDS[this.pick(0, WORDS.length - 1)]), `sonu${this.count}.`].join(' ');
    }

    linesOf(text, width, size) {
        const lines = [[]];
        for (const word of text.split(' ')) {
            if (lines[lines.length - 1].length > 0 && widthOf([...lines[lines.length - 1], word].join(' '), size) > width) lines.push([]);
            lines[lines.length - 1].push(word);
        }
        return lines.map(words => words.join(' '));
    }

    drawLine({ x, width, text, isLast, font }, y, { size, justify }) {
        const gaps = text.split(' ').length - 1;
        this.page.text(x, y, text, { size, font, wordSpacing: justify && !isLast && gaps > 0 ? (width - widthOf(text, size)) / gaps : 0 });
    }

    /** What a column holds, as lines of a height each: { height, draw(x, y) } */
    content(width, style) {
        const blocks = [];
        const { size, leading } = style;
        const prose = (text, font) => {
            this.items.push(text);
            this.linesOf(text, width, size).forEach((line, i, all) => blocks.push({ height: i === all.length - 1 ? leading * 1.4 : leading, draw: (x, y) => this.drawLine({ x, width, text: line, isLast: i === all.length - 1, font }, y, style) }));
        };
        for (let i = 0, count = this.pick(3, 5); i < count; i++) {
            const kind = this.random();
            if (kind < 0.2) prose(`Başlık${++this.count} Hükümler`, 'B');
            if (kind > 0.85) {
                for (const label of ['Davacı', 'Davalı', 'Konu']) {
                    const [name, value] = [`${label}${++this.count}`, `: Kişi${this.count} Örnek`];
                    this.items.push(name + value);
                    blocks.push({ height: leading, draw: (x, y) => this.page.text(x, y, name, { size, font: 'B' }).text(x + size * 5, y, value, { size }) });
                }
                blocks[blocks.length - 1].height *= 1.4;
            } else if (kind > 0.7) {
                const rows = Array.from({ length: 3 }, () => [`Kalem${++this.count}`, `Tutar${this.count}`]);
                this.items.push(...rows.flat());
                const step = size * 1.6;
                blocks.push({ height: step * 3 + leading * 1.5, draw: (x, y) => {
                    const [xs, top] = [[x, x + width / 2, x + width], y - size];
                    for (const at of xs) this.page.line(at, top, at, top + step * 3);
                    for (let k = 0; k <= 3; k++) this.page.line(x, top + step * k, x + width, top + step * k);
                    rows.forEach((row, k) => row.forEach((text, j) => this.page.text(xs[j] + 4, top + step * k + size * 1.1, text, { size })));
                } });
            }
            prose(this.sentence(this.pick(12, 40)));
        }
        return blocks;
    }

    /** Columns that fill the page's width from y down: @returns {number} where they end */
    columns(y, count, style) {
        const gap = this.pick(16, 36);
        const width = (this.page.width - 144 - gap * (count - 1)) / count;
        const blocks = this.content(width, style);
        const total = blocks.reduce((all, { height }) => all + height, 0);
        // Evened out, or as a last page's are: the first ones full, the last one short
        const limit = total / count * (this.random() < 0.5 ? 1 : 1.15) + style.leading;
        let [column, at, bottom] = [0, y, y];
        for (const { height, draw } of blocks) {
            if (at > y && at + height - y > limit && column < count - 1) [column, at] = [column + 1, y];
            draw(72 + column * (width + gap), at);
            at += height;
            bottom = Math.max(bottom, at);
        }
        return bottom;
    }

    /** A paragraph over all of the page's width */
    whole(y, words, style) {
        const text = this.sentence(words);
        this.items.push(text);
        const lines = this.linesOf(text, this.page.width - 144, style.size);
        lines.forEach((line, i) => this.drawLine({ x: 72, width: this.page.width - 144, text: line, isLast: i === lines.length - 1 }, y + i * style.leading, style));
        return y + lines.length * style.leading + style.leading;
    }
}

/** Draw columns with what stands over, between and under them */
function drawLayout(layout) {
    const size = layout.pick(8, 10);
    const style = { size, leading: size * (1.2 + layout.random() * 0.3), justify: layout.random() < 0.6 };
    let y = 90;
    if (layout.random() < 0.7) y = layout.whole(y, layout.pick(16, 40), style);
    y = layout.columns(y, layout.random() < 0.7 ? 2 : 3, style);
    if (layout.random() < 0.6) {
        y = layout.whole(y + style.leading, layout.pick(16, 40), style);
        if (y < 480) layout.columns(y, 2, style);
    }
    // Programs draw a page's header and its number after its text, too
    if (layout.random() < 0.5) layout.page.text(layout.random() < 0.5 ? 72 : 440, 40, 'Örnek Bülten', { size: 9 });
    if (layout.random() < 0.5) layout.page.text(layout.random() < 0.5 ? 284 : 490, 800, layout.random() < 0.5 ? '7' : 'Sayfa: 7', { size: 9 });
    return layout;
}

const layoutOf = seed => drawLayout(new Layout(seed));

/** The texts that aren't whole in some converted ones, or not in their order */
function misplaced(items, found) {
    const text = lettersOf(found.join(''));
    let at = 0;
    return items.filter(item => {
        const next = text.indexOf(lettersOf(item), at);
        if (next >= 0) at = next + lettersOf(item).length;
        return next < 0;
    });
}

test('every text of a page with columns is whole and in its place, in layouts of all kinds', async () => {
    for (let seed = 1; seed <= 60; seed++) {
        const layout = layoutOf(seed);
        const parsed = await convert(layout.pages);
        assert.deepEqual(misplaced(layout.items, texts(parsed.elements)), [], `layout ${seed}`);
    }
});

test('a file that draws its page line by line from the top down keeps every line whole', async () => {
    // Nothing in the order shows the columns there: a line may stand elsewhere, its words may not
    const placeOf = operator => {
        const [, x, y] = operator.match(/ (\S+) (\S+) Tm /) || [];
        return y === undefined ? [-1, 0] : [842 - y, Number(x)];
    };
    for (let seed = 1; seed <= 40; seed++) {
        const layout = new Layout(seed);
        const { page } = layout;
        const { text } = page;
        const lines = [];
        page.text = function (x, y, own, options) {
            lines.push(own);
            return text.call(this, x, y, own, options);
        };
        drawLayout(layout);
        page.operators.sort((a, b) => placeOf(a)[0] - placeOf(b)[0] || placeOf(a)[1] - placeOf(b)[1]);
        // (The one at the very top can be the page's header)
        const { elements, header } = await convert(page);
        const found = lettersOf(texts([...(header || []), ...elements]).join(''));
        assert.deepEqual(lines.filter(line => !found.includes(lettersOf(line))), [], `layout ${seed}`);
    }
});

test('a justified sentence keeps its words where some of them stand right under the values of labels', async () => {
    for (let seed = 1; seed <= 60; seed++) {
        const layout = new Layout(seed);
        const { page } = layout;
        const [size, right] = [layout.pick(9, 12), layout.pick(210, 420)];
        const value = 72 + size * layout.pick(4, 8);
        const labels = ['Davacı', 'Davalı', 'Konu', 'Tarih'].map((name, i) => [`${name}${i}`, `Kişi${i} Örnek`]);
        labels.forEach(([name, own], i) => page.text(72, 90 + i * size * 1.3, name, { size }).text(value, 90 + i * size * 1.3, own, { size }));
        const text = layout.sentence(70);
        let y = page.paragraph(90 + 4 * size * 1.3 + layout.pick(0, 8), text, { size, right, leading: size * 1.3, justify: true });
        labels.forEach(([name, own], i) => page.text(72, y + i * size * 1.3, `${name}b`, { size }).text(value, y + i * size * 1.3, `${own}b`, { size }));
        const parsed = await convert(page);
        const items = [...labels.map(own => own.join('')), text, ...labels.map(own => own.map(part => `${part}b`).join(''))];
        assert.deepEqual(misplaced(items, texts(parsed.elements)), [], `seed ${seed}`);
    }
});

/** A table without upright lines, its texts drawn cell by cell: at the top or in the middle of their row */
function drawRows(layout) {
    const { page } = layout;
    const size = layout.pick(8, 11);
    const style = { size, leading: size * (1.2 + layout.random() * 0.3), justify: layout.random() < 0.5 };
    let y = layout.whole(90, 25, style);
    const [count, gap] = [layout.pick(2, 3), layout.pick(5, 24)];
    const width = (page.width - 144 - gap * (count - 1)) / count;
    const [isMiddle, isRuled, isHeaded] = [0.5, 0.3, 0.4].map(share => layout.random() < share);
    const rule = at => isRuled && page.line(70, at, page.width - 70, at);
    const lefts = Array.from({ length: count }, (_, i) => 72 + i * (width + gap));
    if (isHeaded) {
        const names = lefts.map(() => `Sütun${++layout.count}`);
        layout.items.push(...names);
        names.forEach((name, i) => page.text(lefts[i], y, name, { size, font: 'B' }));
        y += style.leading * 1.6;
    }
    rule(y - size * 1.4);
    for (let i = 0, rows = layout.pick(2, 5); i < rows && y < 560; i++) {
        const cells = lefts.map(() => layout.sentence(layout.pick(8, 34)));
        layout.items.push(...cells);
        const lines = cells.map(text => layout.linesOf(text, width, size));
        const height = Math.max(...lines.map(own => own.length)) * style.leading;
        lines.forEach((own, k) => own.forEach((text, j) => layout.drawLine({ x: lefts[k], width, text, isLast: j === own.length - 1 },
            y + j * style.leading + (isMiddle ? (height - own.length * style.leading) / 2 : 0), style)));
        y += height + size * 0.8;
        rule(y - size * 1.4);
    }
    layout.whole(y + style.leading, 25, style);
    return layout;
}

test('the cells of a table without upright lines are read row by row, each to its end', async () => {
    for (let seed = 1; seed <= 60; seed++) {
        const layout = drawRows(new Layout(seed));
        const parsed = await convert(layout.pages);
        assert.deepEqual(misplaced(layout.items, texts(parsed.elements)), [], `table ${seed}`);
    }
});

test('an amount or a date beside the middle of a text is no column, and every row stays in its table', async () => {
    const page = new PdfPage();
    const rows = [
        ['1.', 'Birinci dönemde ödenmesi gereken kira bedeli ile buna ilişkin ortak giderlerin taraflarca kabul edilen toplam tutarı', '559.711 TL'],
        ['2.', 'İkinci dönemin gecikme faizi', '281.420 TL'],
        ['3.', 'Üçüncü dönemde taşınmazın boşaltılması sırasında yapılan masraflar, bunların faturaları, taşıma giderleri ve anahtar teslimine ilişkin tutanak için ödenen bedelin tamamı ile ortak giderlerin yıl sonunda kesinleşen farkları ve bunlara işleyen faiz, ayrıca onarım giderleri', '301.254 TL'],
        ['4.', 'Dördüncü dönemde eksik yatırılan ve ihtara karşın tamamlanmayan güvence bedelinin kalan bölümü', '893.858 TL']
    ];
    let y = 100;
    for (const [number, text, amount] of rows) {
        const lines = new Layout(1).linesOf(text, 250, 11);
        const middle = y + (lines.length - 1) * 8;
        page.text(72, middle, number, { size: 11 });
        lines.forEach((line, i) => page.text(105, y + i * 16, line, { size: 11 }));
        page.right(523, middle, amount, { size: 11 });
        y += lines.length * 16 + 14;
    }
    const parsed = await convert(page);
    assert.ok(!codes(parsed).includes('pdfColumns'));
    assert.deepEqual(misplaced(rows.map(([, text]) => text), texts(parsed.elements)), []);
    assert.equal(tablesOf(parsed.elements).length, 1);
});

test('a table without lines inside a column is read row by row, too', async () => {
    const page = new PdfPage();
    const [size, leading] = [9, 12];
    const layout = new Layout(3);
    const texts4 = Array.from({ length: 4 }, () => layout.sentence(9));
    const [first, last, right] = [60, 40, 130].map(count => layout.sentence(count));
    let y = page.paragraph(90, first, { size, leading, right: 280 }) + 6;
    for (const cells of [texts4.slice(0, 2), texts4.slice(2)]) {
        const lines = cells.map(text => layout.linesOf(text, 95, size));
        lines.forEach((own, k) => own.forEach((line, i) => page.text(k === 0 ? 72 : 180, y + i * leading, line, { size })));
        y += Math.max(...lines.map(own => own.length)) * leading + 8;
    }
    page.paragraph(y + 6, last, { size, leading, right: 280 });
    page.paragraph(90, right, { size, leading, left: 315 });
    assert.deepEqual(misplaced([first, ...texts4, last, right], texts((await convert(page)).elements)), []);
});

test('dates and names at the middle of the texts beside them never stand inside a sentence', async () => {
    for (let seed = 1; seed <= 25; seed++) {
        const page = new PdfPage();
        const layout = new Layout(seed);
        const size = layout.pick(9, 11);
        const leading = size * (1.2 + layout.random() * 0.6);
        const rows = Array.from({ length: 5 }, (_, i) => [layout.random() < 0.5 ? `1${i}.03.2024` : `Etiket${i}`, layout.sentence(layout.pick(6, 45))]);
        let y = 100;
        for (const [label, text] of rows) {
            const lines = layout.linesOf(text, 320, size);
            page.text(72, y + (lines.length - 1) * leading / 2, label, { size });
            lines.forEach((line, i) => page.text(193, y + i * leading, line, { size }));
            y += lines.length * leading + size * 0.7;
        }
        assert.deepEqual(misplaced(rows.map(([, text]) => text), texts((await convert(page)).elements)), [], `seed ${seed}`);
    }
});

test('two parties side by side, each with an address that runs on, are not read across', async () => {
    const page = new PdfPage();
    const parties = [['Kiraya Veren', 'Örnek Kişi Bir', 'Yeni mahalle örnek sokak üzerindeki binanın ikinci katında bulunan işyeri'],
        ['Kiracı', 'Örnek Kişi İki', 'Eski mahalle deneme caddesi üzerindeki çarşının girişinde bulunan dükkân']];
    parties.forEach((party, k) => {
        const lines = [...party.slice(0, 2), ...new Layout(1).linesOf(party[2], 200, 11)];
        lines.forEach((line, i) => page.text(k === 0 ? 72 : 310, 100 + i * 15, line, { size: 11 }));
    });
    const last = 'Yukarıda adları yazılı taraflar aşağıdaki hükümler üzerinde anlaşmış ve bu sözleşmeyi iki örnek olarak imzalamıştır.';
    page.paragraph(190, last, { size: 11 });
    assert.deepEqual(misplaced([...parties.flat(), last], texts((await convert(page)).elements)), []);
});

test('a header drawn after the text is no part of the columns, nor what stands over them', async () => {
    const page = new PdfPage();
    const [size, leading] = [12, 22];
    const over = 'Tarafların imzaladığı belgeler yukarıda sayılan tarihlerde karşılıklı olarak teslim edilmiştir.';
    const first = 'Birinci sütundaki açıklama taşınmazın teslim tarihini ve kararlaştırılan bedelin hangi aylarda ödeneceğini uzun uzun anlatır, sonra da ödemelerin gecikmesi hâlinde ne olacağını belirtir.';
    const second = 'İkinci sütundaki açıklama ise ihtar yazısının ne zaman gönderildiğini, karşı tarafın buna ne cevap verdiğini ve hangi tanıkların dinleneceğini sırasıyla anlatır.';
    const y = page.paragraph(90, over, { size, leading });
    page.paragraph(y + 12, first, { size, leading, right: 280 });
    page.paragraph(y + 12, second, { size, leading, left: 315 });
    page.text(440, 36, '21 Eylül 2020', { size: 10 });
    const found = texts((await convert(page)).elements);
    assert.deepEqual(misplaced([over, first, second], found), []);
    assert.ok(found.includes(over));
});

test('a table beside a text that ends there is no column of its own', async () => {
    const page = new PdfPage();
    const text = 'Tablonun yanında akan bu açıklama birkaç satır sürer ve tablonun yanı boyunca devam eder, böylece yanındaki tutarların neye ait olduğunu belirtir.';
    const y = page.paragraph(100, text, { right: 300 });
    page.paragraph(y + 8, 'Yukarıdaki tablonun değerlendirilmesini dileriz.', { right: 300 });
    page.table([320, 420, 520], [88, 108, 128, 148], [['Kira', '900 TL'], ['Faiz', '90 TL'], ['Masraf', '45 TL']]);
    const parsed = await convert(page);
    assert.ok(!codes(parsed).includes('pdfColumns'));
    assert.equal(tablesOf(parsed.elements).length, 1);
    assert.ok(texts(parsed.elements).includes(text));
});

test('a label of several lines beside a running text is read before it, not inside it', async () => {
    const [size, leading] = [11, 14];
    const answer = 'Karşı tarafın gönderdiği yazıda ödemenin yapıldığı ileri sürülmüş, ancak buna ilişkin bir belge sunulmamış ve süre de verilmemiştir. ' +
        'Bu yazıya verilen cevapta ödemenin hesaba geçmediği bildirilmiş, bankadan alınan hesap özeti de yazıya eklenerek iletilmiştir.';
    for (const label of [['Uyuşmazlığın', 'Çözümü'], ['Uyuşmazlığın', 'Dostane', 'Çözümü']]) {
        const page = new PdfPage();
        page.centered(164, 'Madde 2 - Delillerin Değerlendirilmesi', { size: 13, font: 'B' });
        label.forEach((line, i) => page.text(76, 220 + i * leading, line, { size, font: 'B' }));
        page.paragraph(220, answer, { size, leading, left: 184, right: 519 });
        const found = texts((await convert(page)).elements);
        assert.deepEqual(misplaced([label.join(''), answer], found), [], found.join(' | '));
    }
});

test('the lines of a table at the head of a column are the table\'s, however far over its text', async () => {
    const page = new PdfPage();
    const text = 'Birinci sütundaki açıklama taşınmazın teslim tarihini ve kararlaştırılan bedelin hangi aylarda ödeneceğini uzun uzun anlatır, sonra da ' +
        'ödemelerin gecikmesi hâlinde ne olacağını, tarafların hangi hâllerde sözleşmeyi sona erdirebileceğini ve bunun nasıl bildirileceğini belirtir.';
    page.paragraph(100, text, { size: 11, leading: 15, right: 280 });
    const rows = [['Sorumlu', 'Oran', 'Pay'], ['Banka', '20', '9/13'], ['Kiracı', '64', '8/24'], ['Sürücü', '90', '6/15']];
    for (const y of [91, 122, 206]) page.line(315, y, 523, y, 1.5);
    rows.forEach((row, i) => row.forEach((own, j) => page.text([320, 420, 480][j], 115 + i * 27, own, { size: 11, font: i === 0 ? 'B' : 'T' })));
    const last = 'Bu çizelgedeki oranlar tarafların kabul ettiği oranlardır ve başka bir belgeyle değiştirilmemiştir, bunun aksini ileri süren taraf ispatlamakla yükümlüdür.';
    page.paragraph(226, last, { size: 11, leading: 15, left: 315 });
    const parsed = await convert(page);
    const found = texts(parsed.elements);
    assert.deepEqual(misplaced([text, ...rows.flat(), last], found), []);
    assert.equal(tablesOf(parsed.elements).length, 1);
    assert.ok(!found.some(own => /_{4}/.test(own)), found.join(' | '));
});

test('a heading shaded beside a shaded table heads no row of it', async () => {
    const page = new PdfPage();
    const size = 11;
    const prose = ['Alacaklı bu çizelgedeki tutarların tamamını talep etmiş, karşı taraf ise bunların bir bölümünün ödendiğini ileri sürerek belgelerini sunmuştur.',
        'Yıllık izin süresi işe giriş tarihine göre hesaplanmış, kullanılmayan günlerin ücreti ise son ücret üzerinden belirlenmiş ve bu çizelgeye alınmamıştır.'];
    page.text(72, 40, 'Örnek Bülten', { size: 9 }).text(515, 40, '5', { size: 9 });
    [['Taksit', 'Tutar'], ['2.', '900 TL'], ['3.', '450 TL'], ['4.', '310 TL']].forEach((row, i) => {
        if (i % 2 === 0) page.fill(72, 56 + i * 16, 280, 72 + i * 16, '0.9 0.9 0.9');
        row.forEach((own, j) => page.text([80, 200][j], 68 + i * 16, own, { size }));
    });
    page.paragraph(144, prose[0], { size, leading: 21, right: 280, indent: 42, justify: true });
    page.fill(315, 56, 523, 72, '0.9 0.9 0.9').text(315, 68, 'Yıllık İzin', { size, font: 'B' });
    page.paragraph(92, prose[1], { size, leading: 21, left: 315, indent: 42, justify: true });
    assert.deepEqual(misplaced([prose[0], 'Yıllık İzin', prose[1]], texts((await convert(page)).elements)), []);
});

test('an item that goes on in the next column stays one where the page has only items left in its columns', async () => {
    const [size, leading] = [11, 15];
    const prose = 'Taraflar arasındaki yazışmalarda bu hususlar ayrıntılı olarak ele alınmış, belgelerin birer örneği karşı tarafa gönderilmiş ve süresi içinde cevap verilmesi istenmiştir. ';
    const first = new PdfPage();
    for (const left of [72, 315]) first.paragraph(90, `${prose.repeat(8).trim()}`, { size, leading, left, right: left + 208 });
    const second = new PdfPage();
    const item = '5. Yüklenici tarafından ödenen bedel yönünden kusur davalıdadır. Bu nedenle yapılan inceleme sonunda düzenlenen raporda işin süresinde bitirilmediği, eksiklerin giderilmediği ve bunların bedelinin istenebileceği ' +
        'belirtilmiştir; karşı taraf ise bunu kabul etmemiş, yeni bir inceleme yapılmasını istemiştir ve buna ilişkin yazısını da dosyaya koymuştur.';
    const lines = new Layout(1).linesOf(item, 145, size);
    lines.forEach((line, i) => {
        const [left, k] = i < lines.length / 2 ? [109, i] : [352, i - Math.ceil(lines.length / 2)];
        second.text(left + (i === 0 ? 0 : 12), 90 + k * leading, line, { size });
    });
    second.paragraph(300, prose.repeat(2).trim(), { size, leading });
    const found = texts((await convert([first, second])).elements).map(lettersOf);
    assert.ok(found.some(text => lettersOf(item).endsWith(text) && text.length > item.length * 0.7), found.join(' | '));
});

test('the text of a cell beside one at its foot is not cut where the other one starts', async () => {
    const page = new PdfPage();
    const [size, leading] = [10, 12];
    const cell = 'Davacı taraf dilekçesinde taşınmazın anahtarlarının süresinde teslim edildiğini, buna karşın ödenmesi gereken bedelin eksik yatırıldığını ve bu nedenle yazılı olarak ' +
        'ihtar gönderdiğini, ancak ihtara hiçbir cevap alamadığını, bunun üzerine davayı açmak zorunda kaldığını ayrıntılı biçimde anlatmıştır.';
    const beside = 'Davalı taraf bu bedelin tamamını yatırdığını, belgelerini de sunduğunu bildirmiştir.';
    const end = page.paragraph(120, cell, { size, leading, left: 76, right: 236 });
    const lines = new Layout(1).linesOf(beside, 160, size);
    page.paragraph(end - lines.length * leading, beside, { size, leading, left: 258, right: 418 });
    page.paragraph(end + 30, 'Yukarıda yazılı olanlar tarafların kendi beyanlarıdır ve dosyadaki belgelerle birlikte değerlendirilmek üzere buraya aynen alınmıştır.');
    const found = texts((await convert(page)).elements);
    assert.deepEqual([cell, beside].filter(text => !found.includes(text)), []);
});

const cellsOf = table => Array.from(table.rows, row => Array.from(row.cells, cell => texts(cell.blocks || cell.paragraphs).join('|')));

test('lines drawn between the texts beside a cell over several rows part them', async () => {
    const page = new PdfPage();
    const size = 10;
    const groups = [['Davacı', [['Vekaletname sureti ve ekleri', 'Bekleniyor'], ['Tapu kaydının tasdikli örneği', 'Sunuldu'], ['İhtarname sureti', 'Bekleniyor'], ['Ticaret sicil gazetesi ilanı', 'Sunuldu']]],
        ['Müdahil taraf', [['İhtarname sureti', 'Celp edilecek'], ['Epikriz raporu', 'Bekleniyor']]]];
    page.line(72, 100, 430, 100, 2).text(76, 113, 'Taraf', { size }).text(155, 113, 'Delil', { size }).text(332, 113, 'Durum', { size }).line(72, 120, 430, 120);
    let y = 120;
    for (const [name, rows] of groups) {
        page.text(76, y + rows.length * 10 + 3, name, { size });
        rows.forEach(([left, right], i) => {
            page.text(155, y + 13 + i * 20, left, { size }).text(332, y + 13 + i * 20, right, { size });
            page.line(i === rows.length - 1 ? 72 : 151, y + 20 + i * 20, 430, y + 20 + i * 20);
        });
        y += rows.length * 20;
    }
    const cells = tablesOf((await convert(page)).elements).flatMap(cellsOf).flat();
    assert.deepEqual(groups.flatMap(([, rows]) => rows.flat()).filter(text => !cells.includes(text)), []);
});

/** Two pages of one table without upright lines; its last rows stand on the second one */
function tableOverPages(layout, rows, from) {
    const [size, leading] = [10, 13];
    const pages = [new PdfPage(), new PdfPage()];
    const height = row => Math.max(...row.map(lines => lines.length)) * leading + 10;
    const drawRow = (page, y, row) => row.forEach((lines, k) => lines.forEach((line, i) => page.text(k === 0 ? 72 : 310, y + i * leading, line, { size })));
    const drawn = rows.map(row => row.map(text => layout.linesOf(text, 200, size)));
    let y = pages[0].height - 60 - drawn.slice(0, from).reduce((sum, row) => sum + height(row), 0);
    for (const row of drawn.slice(0, from)) {
        drawRow(pages[0], y, row);
        y += height(row);
    }
    y = 80;
    for (const row of drawn.slice(from)) {
        drawRow(pages[1], y, row);
        y += height(row);
    }
    pages[1].paragraph(y + 40, layout.sentence(40), { size, leading });
    return pages;
}

test('a row alone at the top of the next page goes on with the table', async () => {
    const layout = new Layout(11);
    const rows = [[40, 30], [22, 14], [35, 26], [44, 38]].map(counts => counts.map(count => layout.sentence(count)));
    const { elements } = await convert(tableOverPages(layout, rows, 3));
    assert.deepEqual(tablesOf(elements).flatMap(cellsOf).slice(-1), [rows[3]]);
});

test('the rest of a cell cut by the page stands under the heading repeated there, never in it', async () => {
    const [size, leading] = [10, 15];
    const layout = new Layout(12);
    const pages = [new PdfPage(), new PdfPage()];
    const drawRow = (page, y, texts) => texts.forEach((lines, k) => lines.forEach((line, i) => page.text(k === 0 ? 77 : 278, y + i * leading, line, { size })));
    const heads = (page, y) => {
        for (const at of [y - 14, y + 6]) page.line(71, at, 473, at);
        page.text(158, y, 'İddia', { size, font: 'B' }).text(355, y, 'Yanıt', { size, font: 'B' });
    };
    const rows = [[24, 30], [28, 20], [16, 40], [36, 26], [20, 14]].map(counts => counts.map(count => layout.linesOf(layout.sentence(count), 188, size)));
    const heightOf = row => Math.max(...row.map(lines => lines.length)) * leading + 12;
    const cut = rows[2][1].length - 2;
    let y = pages[0].height - 60 - (heightOf(rows[0]) + heightOf(rows[1]) + cut * leading);
    heads(pages[0], y - 24);
    for (const row of rows.slice(0, 3)) {
        drawRow(pages[0], y, row === rows[2] ? [row[0], row[1].slice(0, cut)] : row);
        y += heightOf(row);
    }
    heads(pages[1], 57);
    drawRow(pages[1], 74, [[], rows[2][1].slice(cut)]);
    y = 74 + 2 * leading + 5;
    for (const row of rows.slice(3)) {
        drawRow(pages[1], y, row);
        y += heightOf(row);
    }
    const cells = tablesOf((await convert(pages)).elements).flatMap(cellsOf);
    assert.deepEqual(cells.filter(row => row.some(text => /İddia|Yanıt/.test(text))).filter(row => row.join() !== 'İddia,Yanıt'), []);
    assert.deepEqual(rows.slice(3).map(row => row.map(lines => lines.join(' '))).filter(row => !cells.some(own => own.join() === row.join())), []);
});

test('a row whose label is shorter than the one above it stays in their table', async () => {
    for (let seed = 1; seed <= 12; seed++) {
        const layout = new Layout(seed);
        const page = new PdfPage();
        const [size, leading] = [10, 12.5];
        const rows = [[['Sigorta Yükümlülüğü'], layout.sentence(24)], [['Kişisel Verilerin', 'Korunması'], layout.sentence(24)]];
        let y = page.paragraph(100, layout.sentence(50), { size, leading: 20 }) + 20;
        page.text(76, y - 5, 'Başlık', { size, font: 'B' }).text(206, y - 5, 'Değerlendirme', { size, font: 'B' }).line(72, y, 520, y);
        for (const [labels, text] of rows) {
            const lines = layout.linesOf(text, 310, size);
            labels.forEach((line, i) => page.text(76, y + 13 + i * leading, line, { size }));
            lines.forEach((line, i) => page.text(206, y + 13 + i * leading, line, { size }));
            y += lines.length * leading + 5;
            page.line(72, y, 520, y);
        }
        page.paragraph(y + 25, layout.sentence(60), { size, leading: 20 });
        const cells = tablesOf((await convert(page)).elements).flatMap(cellsOf).map(own => own.join().replace(/\|/g, ' '));
        assert.deepEqual(rows.map(([labels, text]) => `${labels.join(' ')},${text}`).filter(row => !cells.includes(row)), [], `seed ${seed}`);
    }
});

test('notes under columns that stand in no column stay under the text, though what is over the columns is small too', async () => {
    const layout = new Layout(31);
    const page = new PdfPage();
    const next = new PdfPage();
    const abstract = layout.sentence(60);
    page.text(200, 80, 'İnceleme Yazısı', { size: 14, font: 'B' }).paragraph(120, abstract, { size: 8, leading: 11 });
    const [first, second] = [layout.linesOf(layout.sentence(190), 208, 10), layout.linesOf(layout.sentence(330), 208, 10)];
    const lineOf = (own, x, y, text) => own.text(x, y, text, { size: 10 });
    first.slice(0, 38).forEach((line, i) => lineOf(page, 72, 214.5 + i * 13.5, line));
    second.slice(0, 38).forEach((line, i) => lineOf(page, 316, 214.5 + i * 13.5, line));
    page.line(72, 724, 186, 724, 0.3);
    const notes = [layout.sentence(24), layout.sentence(30)];
    let y = 737;
    notes.forEach((note, i) => {
        page.text(72, y - 3, String(i + 1), { size: 5 });
        y = page.paragraph(y, note, { left: 78, size: 8, leading: 11 }) + 3;
    });
    second.slice(38).forEach((line, i) => lineOf(next, 72, 90 + i * 13.5, line));
    next.paragraph(400, layout.sentence(120), { size: 10, leading: 13.5 });
    const found = texts((await convert([page, next])).elements).map(lettersOf).join('');
    assert.ok(found.includes(lettersOf(second.join(' '))), 'the text goes on over the page');
});

test('a heading centered under columns is none of the last one', async () => {
    const layout = new Layout(32);
    const page = new PdfPage();
    const sides = [layout.sentence(30), layout.sentence(30)];
    sides.forEach((text, k) => page.paragraph(90, text, { left: 142 + k * 232, right: 236 + k * 232, size: 10, leading: 13.5 }));
    const y = 90 + Math.max(...sides.map(text => layout.linesOf(text, 94, 10).length)) * 13.5 + 20;
    page.text((page.width - widthOf('Kaynaklar', 12)) / 2, y, 'Kaynaklar');
    page.paragraph(y + 30, layout.sentence(60), { size: 10, leading: 15 });
    const { elements } = await convert(page);
    const heading = Array.from(elements).find(element => element.type !== 'table' && textOf(element) === 'Kaynaklar');
    assert.ok(heading && heading.alignment === 'center', 'centered on the page');
    assert.deepEqual(misplaced(sides, texts(elements)), []);
});

test('rows over the one with a short cell at its middle stay rows of their own', async () => {
    const page = new PdfPage();
    const rows = [[1, 'Servis sorumlusu kombiyi ekte sunulan yazıyla\nsaklamıştır.', ''], [2, 'Bunun üzerine taşeron firma kapıdaki levhayı tek taraflı\nolarak askıya almış ve bunu bildirmiştir. Yaklaşık iki yıl\nsonra kabul eksiklerini sözlü uyarıya rağmen\nertelemiştir.', ''],
        [3, 'Belediye ile şirket arasında bedel üzerinden\nanlaşma sağlanmış, ancak değer esas alınmıştır.', 'Evet'], [4, 'Kanun hükmü uyarınca bu yönde başka\nbir açıklama getirilmemiştir.', 'Kısmen']];
    page.text(258, 90, 'IV. Yürürlük', { font: 'B' });
    let y = 110;
    for (const [number, text, answer] of rows) {
        page.text(86, y, String(number), { size: 11 });
        text.split('\n').forEach((line, i) => page.text(114, y + i * 14, line, { size: 11 }));
        if (answer) page.text(474, y, answer, { size: 11 });
        y += text.split('\n').length * 14 + 4;
    }
    const cells = tablesOf((await convert(page)).elements).flatMap(cellsOf);
    assert.deepEqual(cells.filter(row => /1.*2|2.*3|3.*4/.test(row[0]) || row.some(text => text.includes('Yürürlük'))), []);
});

test('the last lines of a text in columns stay columns, not the one row of a table', async () => {
    const layout = new Layout(41);
    const pages = [new PdfPage(), new PdfPage()];
    const style = { size: 10.5, leading: 15.5 };
    const items = [100, 100].map(() => layout.sentence(150));
    items.forEach((text, k) => pages[0].paragraph(80, text, { left: 50 + k * 260, right: 295 + k * 260, justify: true, ...style }));
    const last = [layout.sentence(12), layout.sentence(11)];
    pages[1].text(86, 61, 'V- TANIMLAR', { size: 10.5, font: 'B' });
    last.forEach((text, k) => {
        const [first, ...rest] = layout.linesOf(text, 205, 10.5);
        pages[1].text(k === 0 ? 86 : 346, k === 0 ? 85 : 61, first, { size: 10.5 });
        rest.forEach((line, i) => pages[1].text(50 + k * 260, (k === 0 ? 85 : 61) + (i + 1) * 15.5, line, { size: 10.5 }));
    });
    pages[1].paragraph(170, layout.sentence(80), { left: 50, right: 556, ...style });
    const { elements } = await convert(pages);
    assert.equal(tablesOf(elements).length, 0);
    assert.deepEqual(misplaced([...items, 'V- TANIMLAR', ...last], texts(elements)), []);
});

test('numbered rows shaded in turn stay apart where a short cell stands beside only some of them', async () => {
    for (const isShaded of [true, false]) {
        const layout = new Layout(51);
        const page = new PdfPage();
        const rows = [[44, ''], [18, 'Hayır'], [17, 'Evet'], [18, ''], [18, 'Hayır'], [17, '']].map(([count, answer], i) => [String(i + 1), layout.linesOf(layout.sentence(count), 350, 12), answer]);
        let y = 120;
        rows.forEach(([number, lines, answer], i) => {
            const height = lines.length * 15.75;
            if (isShaded && i % 2 === 0) for (const [from, to] of [[71, 109], [109, 475], [475, 523]]) page.fill(from, y - 11.5, to, y - 11.5 + height, '0.9 0.9 0.9');
            page.text(88, y, number);
            lines.forEach((line, k) => page.text(114, y + k * 15.75, line));
            if (answer) page.text(484, y, answer);
            y += height;
        });
        const cells = tablesOf((await convert(page)).elements).flatMap(cellsOf).map(own => own.join('/'));
        const expected = rows.map(([number, lines, answer]) => [number, lines.join(' '), ...(answer ? [answer] : [])].join('/'));
        assert.deepEqual(expected.filter(row => !cells.some(own => own.replace(/\/+$/, '') === row)), [], `shaded ${isShaded}`);
    }
});

test('a table without lines that has several totals under it is read row by row', async () => {
    const page = new PdfPage();
    const size = 10;
    const row = (y, name, unit, count, price, sum) => {
        page.text(70, y, name, { size });
        page.text(222 - widthOf(unit, size) / 2, y, unit, { size });
        page.text(262, y, count, { size });
        page.right(400, y, price, { size }).right(515, y, sum, { size });
    };
    row(100, 'Hizmet Kalemi', 'Birim', 'Miktar', 'Birim Fiyat', 'Tutar');
    const names = ['Mantolama', 'İhbar tazminatı', 'Kıdem tazminatı', 'Asansör revizyonu', 'Hafta tatili ücreti'];
    names.forEach((name, i) => row(114 + i * 14, name, ['ay', 'saat', 'ad.', 'm²', 'ay'][i], String(75 + i * 31), `${479 + i},80 TL`, `${6 + i}.742.310,90 TL`));
    ['Ara Toplam', 'KDV (%20)', 'Genel Toplam'].forEach((name, i) => page.right(400, 184 + i * 14, name, { size }).right(515, 184 + i * 14, `${32 + i}.385,31 TL`, { size }));
    page.paragraph(250, `Kefil ${Array.from({ length: 40 }, (_, i) => WORDS[(i * 5) % WORDS.length]).join(' ')}.`, { left: 70, right: 525 });
    const parsed = await convert(page);
    const text = texts(parsed.elements).join('→');
    assert.match(text, /Mantolama→ay→75→479,80 TL→6\.742\.310,90 TL→/);
    assert.match(text, /Genel Toplam→34\.385,31 TL/);
});

test('the line under a table without lines is never cut where the table is parted', async () => {
    const page = new PdfPage();
    const size = 10;
    const row = (y, name, unit, count, price) => {
        page.text(72, y, name, { size });
        page.text(222 - widthOf(unit, size) / 2, y, unit, { size });
        page.text(274, y, count, { size });
        page.right(400, y, price, { size });
        page.right(515, y, price, { size });
    };
    row(100, 'Hizmet Kalemi', 'Birim', 'Miktar', 'Tutar');
    ['Güvenlik hizmeti', 'Hafta tatili ücreti', 'Güvenlik hizmeti', 'Zemin etüdü'].forEach((name, i) => row(114 + i * 14, name, ['ad.', 'ay', 'ay', 'ay'][i], String(54 + i * 31), `${438 + i},40`));
    // Drawn word by word, with a wide space right under the strip
    let x = 72;
    for (const word of ['Muhasebe', 'yetkilisi,', 'bozuk', 'kombiyi', 'gerekli', 'özeni', 'göstererek', 'belgelendirmiştir;', 'durum']) {
        if (word === 'gerekli') x += 9;
        page.text(x, 186, word);
        x += widthOf(word, 12) + 4;
    }
    page.text(72, 204, 'fotoğraflarla ortaya konmuştur ve karşılıksız kalmıştır.');
    const parsed = await convert(page);
    const text = texts(parsed.elements).join('→');
    assert.match(text, /bozuk kombiyi\s+gerekli özeni göstererek/);
    assert.match(text, /Zemin etüdü→ay→147→441,40/);
});

test('the last line of a quotation right over a table without lines is not its first row', async () => {
    const page = new PdfPage();
    const row = (y, cells) => cells.forEach(([x0, x1, text]) => page.text(x0, y, text, { size: 11, wordSpacing: (x1 - x0 - widthOf(text, 11)) / Math.max(1, text.split(' ').length - 1) }));
    ['"Gerekçesiz doğmuş eksik birlikte faiziyle iade değerlendirilmemiş dava', 'olup açma tarihinde ayrıca nedenle, sonra ayrıca olup, bu kanun', 'incelemesi düzenlenmiş için alacağın anahtarını gerekçesiz birlikte',
        'faiziyle faiziyle zorunluluğu sunulan bedelin kiracı yazılı olarak', 'sonuçsuz iade birlikte alacağın sunulan iade doğmuş, edilmemiş'].forEach((text, i) => row(170 + i * 12.8, [[141, 525, text]]));
    page.text(141, 234.4, 'düzenleme yazısı sunulmuştur."', { size: 11 });
    // Cell after cell, each with all its lines
    const cells = [[108, ['Değerlendirilen', 'olup sıra']], [193.5, ['Kanun için kiracı da', 'alacağın açma açma', 'nedenle kiracı']], [360, ['Da açma iade vermiş bedelin', 'tutanak açma başvuru']]];
    for (const [x, y, text] of [[112, 256, 'Fakat birlikte'], [130, 269, 'sıra'], [238, 256, 'Müvekkil'], [360, 256, 'Belge sırası']]) page.text(x, y, text, { size: 11 });
    for (let n = 0; n < 5; n++) for (const [x0, lines] of cells) lines.forEach((text, i) => page.text(x0, 289 + n * 44 + i * 12.8, text, { size: 11 }));
    const parsed = await convert(page);
    assert.ok(tablesOf(parsed.elements).length > 0);
    assert.ok(!tablesOf(parsed.elements).some(table => texts([table]).join(' ').includes('sunulmuştur')));
});

test('a row\'s number drawn first, in the middle of its height, stands beside the texts of its long cells', async () => {
    const page = new PdfPage();
    const size = 11;
    page.text(96, 90, 'Madde', { size, font: 'B' }).text(207, 90, 'Mevcut Metin', { size, font: 'B' }).text(404, 90, 'Önerilen Metin', { size, font: 'B' }).line(85, 97, 538, 97);
    let top = 118;
    const cells = [];
    const textOf = (mark, count) => `${mark} ${Array.from({ length: count }, (_, n) => WORDS[(count + n * 5) % WORDS.length]).join(' ')} ${mark}`;
    for (const [i, [left, right]] of [[24, 10], [16, 22], [26, 27], [17, 13]].entries()) {
        const texts = [textOf(`Eski${i}`, left), textOf(`Yeni${i}`, right)];
        const options = [{ left: 143, right: 335 }, { left: 343, right: 535 }].map(own => ({ ...own, size, leading: 13.4, justify: true }));
        const ends = texts.map((text, k) => new PdfPage().paragraph(0, text, options[k]));
        const height = Math.max(...ends);
        page.text(107, top + (height - 13.4) / 2, String(22 + i), { size, font: 'B' });
        texts.forEach((text, k) => page.paragraph(top + (height - ends[k]) / 2, text, options[k]));
        cells.push(...texts);
        top += height + 14;
    }
    const all = texts((await convert(page)).elements).join('→');
    for (const text of cells) assert.ok(all.includes(text), `${text}\n${all}`);
});

test('cells of several lines beside a row\'s further cells fill their side as a column does, rows of one line each don\'t', () => {
    const { PdfParser } = loadConverter();
    const size = 11;
    const wordsAt = (y, ...spans) => spans.map(([x0, x1, text], i) => ({ text, x0, x1, gap: i > 0 ? x0 - spans[i - 1][1] : 0, spaces: 0, spacesWidth: 0, chars: [{ y, size, font: {}, text }] }));
    const lineAt = (y, ...spans) => ({ y, size, x0: spans[0][0], x1: spans[spans.length - 1][1], text: spans.map(([, , text]) => text).join(' '), words: wordsAt(y, ...spans) });
    const label = i => lineAt(140 + i * 13, [80, 130, 'Örnek'], [133, 170, 'belge'], [173, 230, 'sunulan']);
    const value = i => lineAt(140 + i * 13, [246, 300, 'kısım'], [470, 495, 'on'], [498, 519, 'lira']);
    const areas = [{ left: 78, right: 232 }, { left: 246, right: 519 }];
    const page = { width: 595, height: 842 };
    const parser = new PdfParser();
    parser.areRows = () => false;
    parser.splitsAgain = () => false;
    const areColumns = (first, second) => parser.areColumns([first, second], areas, { left: 71, right: 524 }, page, 0);
    const lines = Array.from({ length: 18 }, (_, i) => i);
    assert.equal(areColumns(lines.map(label), lines.filter(i => i % 3 === 0).map(value)), true);
    assert.equal(areColumns(lines.map(label), lines.map(value)), false);
});
