const { test } = require('node:test');
const assert = require('node:assert/strict');
const { PdfPage, buildPdf, convertPdf, widthOf } = require('./helpers/pdf');

// The order a PDF's texts are written in, and that each stays whole: columns and what stands at
// their feet, labels beside texts that wrap, tables in cells, running headers and page numbers

const textOf = paragraph => paragraph.runs.map(run => (run.type === 'tab' ? '→' : run.type === 'image' ? '[image]' : run.text)).join('');
/** The texts of some elements in order, tables as [cell | cell || cell | cell], empty lines left out */
const texts = elements => Array.from(elements || [], element => {
    if (element.type === 'pageBreak') return '<break>';
    if (element.type !== 'table') return textOf(element);
    return `[${Array.from(element.rows, row => Array.from(row.cells, cell => texts(cell.blocks || cell.paragraphs).join(' / ')).join(' | ')).join(' || ')}]`;
}).filter(text => text !== '');
const codes = parsed => Array.from(parsed.findings, ({ code }) => code);
const convert = async pages => (await convertPdf(buildPdf([].concat(pages)))).parsed;

const WORDS = ('dava sözleşme taraf ödeme fesih ihtar belge tanık rapor karar kayıt teslim kusur zarar bedel süre talep cevap delil ortak ' +
    'şirket vekil madde hüküm kurul genel').split(' ');
/** A sentence of `count` words that begins with its name, another one for each name */
const prose = (name, count = 60) => {
    let seed = [...name].reduce((value, letter) => (value * 31 + letter.codePointAt(0)) % 1009, 7);
    return [name, ...Array.from({ length: count - 2 }, (_, i) => WORDS[(seed = (seed * 7 + i + 3) % 1009) % WORDS.length]), 'sonu.'].join(' ');
};
/** A page full of paragraphs of its own */
const fullPage = (name, { from = 90, to = 740 } = {}) => {
    const page = new PdfPage();
    for (let y = from, i = 1; y < to; i++) y = page.paragraph(y, prose(`${name}${i}`, 40), { leading: 16, justify: true }) + 6;
    return page;
};

// ---- Headers, footers and page numbers -----------------------------------------------------------

test('a header stays one where the first pages have a longer version of it', async () => {
    const pages = Array.from({ length: 8 }, (_, i) => fullPage(`S${i}n`).right(523, 40, i < 3 ? 'Örnek Bakım Rehberi Taslak Metin' : 'Örnek Bakım Rehberi', { size: 9 }));
    const parsed = await convert(pages);
    assert.deepEqual(texts(parsed.header), ['Örnek Bakım Rehberi']);
    assert.equal(texts(parsed.elements).filter(text => text.includes('Örnek Bakım Rehberi')).length, 3);
    assert.ok(codes(parsed).includes('pdfVaryingHeaders'));
    // The names of two chapters aren't versions of each other
    const chapters = Array.from({ length: 8 }, (_, i) => fullPage(`B${i}n`).right(523, 40, i < 3 ? 'Genel Hükümler' : 'Özel Hükümler', { size: 9 }));
    assert.equal(texts((await convert(chapters)).header).length, 0);
});

test('a small line at the foot of most pages is a footer though the text of one comes close to it', async () => {
    const stamp = 'Bu tutanak yönetimce onaylanmıştır.';
    const pages = Array.from({ length: 8 }, (_, i) => {
        const page = fullPage(`S${i}n`, { to: 700 });
        if (i === 2) page.text(72, 800, 'Tarih: 05.03.2025');
        return i < 7 ? page.text(30, 812, stamp, { size: 9 }) : page;
    });
    const parsed = await convert(pages);
    assert.deepEqual(texts(parsed.footer), [stamp]);
    assert.equal(texts(parsed.elements).filter(text => text.includes(stamp)).length, 0);
    assert.ok(texts(parsed.elements).includes('Tarih: 05.03.2025'));
});

test('a number alone over the text counts the pages in type a little larger than the text\'s', async () => {
    const pagesWith = size => [1, 2, 3].map(i => {
        const page = new PdfPage();
        for (let y = 90, k = 1; y < 740; k++) y = page.paragraph(y, prose(`P${i}n${k}`, 40), { size: 10, leading: 14, justify: true }) + 6;
        return page.centered(40, String(i), { size });
    });
    for (const size of [11, 12, 13]) {
        const parsed = await convert(pagesWith(size));
        assert.ok(parsed.pageNumber, String(size));
        assert.equal(texts(parsed.elements).filter(text => /^\d$/.test(text)).length, 0, String(size));
    }
    // One much larger is a chapter's
    assert.equal(texts((await convert(pagesWith(20))).elements).filter(text => /^\d$/.test(text)).length, 3);
});

test('a scan that isn\'t counted leaves the page number on the pages around it', async () => {
    const scan = () => new PdfPage().image(72, 72, 523, 770);
    const name = 'Örnek Çeviri Bürosu';
    const numbered = i => fullPage(`S${i}n`, { to: 700 }).text(72, 800, name).text(300, 800, String(i));
    for (const pages of [[numbered(1), scan(), numbered(2), numbered(3)], [numbered(1), scan(), numbered(2)]]) {
        const parsed = await convert(pages);
        assert.equal(texts(parsed.elements).filter(text => text.includes(name)).length, 0);
        assert.deepEqual(texts(parsed.footer), [name]);
        // It would come out as another number
        assert.ok(!parsed.pageNumber && codes(parsed).includes('pdfPageNumbers'));
    }
});

// ---- Footnotes -------------------------------------------------------------------------------------

test('a footnote can start with a number right after its raised mark', async () => {
    const [first, second] = [fullPage('Birinci', { to: 500 }), fullPage('İkinci', { to: 300 })];
    first.text(72, 620, 'Bildirim yazılı yapılır.').text(72 + widthOf('Bildirim yazılı yapılır.', 12), 616, '1', { size: 7 });
    first.line(72, 700, 216, 700).text(72, 710, '1', { size: 6 }).text(75, 714, '4857 sayılı Kanun uyarınca.', { size: 10 })
        .text(72, 722, '2', { size: 6 }).text(75, 726, '12 Mart tarihli tutanak.', { size: 10 });
    const parsed = await convert([first, second]);
    assert.deepEqual(texts(parsed.elements).slice(-2), ['14857 sayılı Kanun uyarınca.', '212 Mart tarihli tutanak.']);
    assert.ok(codes(parsed).includes('pdfFootnotes'));
    assert.ok(!texts(parsed.elements).some(text => /^_+$/.test(text)));
});

/** Two columns of prose from y 90 on */
const twoColumns = (page, { to = 660, size = 11 } = {}) => {
    ['Sol', 'Sağ'].forEach((name, side) => {
        const [left, right] = [[72, 285], [310, 523]][side];
        for (let y = 90, i = 1; y < to; i++) y = page.paragraph(y, prose(`${name}${i}`, 24), { left, right, size, leading: 14, justify: true }) + 6;
    });
    return page;
};

test('a raised mark stays in its sentence beside a column whose lines stand a little higher', async () => {
    for (const lower of [-5, -3, 3, 5, 6]) {
        const page = new PdfPage();
        const [text, mark] = ['Eksik belge sonradan verildi.', '3'];
        [[72, 285], [310, 523]].forEach(([left, right], side) => {
            for (let y = 100 + side * lower, i = 0; i < 6; i++) {
                y = page.paragraph(y, prose(`${side ? 'Sağ' : 'Sol'}${i}`, 20 + (i + side) % 2 * 12), { left, right, size: 11, leading: 14, justify: true });
                page.text(left, y, text, { size: 11 }).text(left + widthOf(text, 11), y - 4.5, mark, { size: 6 });
                y += 20;
            }
        });
        const shown = texts((await convert(page)).elements);
        assert.equal(shown.filter(own => own === mark).length, 0, String(lower));
        assert.equal(shown.filter(own => own.includes(text + mark)).length, 12, String(lower));
    }
});

test('the footnotes under each column follow each other at the end', async () => {
    const note = (page, left, y, mark, text) => page.text(left, y - 3, mark, { size: 5 }).text(left + 3, y, text, { size: 9 });
    for (const [hasLeft, hasRight] of [[true, false], [false, true], [true, true]]) {
        const page = twoColumns(new PdfPage());
        if (hasLeft) note(note(page.line(72, 720, 136, 720), 72, 732, '1', 'Örnek eser, s. 41.'), 72, 744, '2', 'Örnek eser, s. 42.');
        if (hasRight) note(page.line(310, 732, 374, 732), 310, 744, '3', '4857 sayılı Kanun.');
        const parsed = await convert([page, fullPage('Son', { to: 200 })]);
        const shown = texts(parsed.elements);
        const notes = [...(hasLeft ? ['1Örnek eser, s. 41.', '2Örnek eser, s. 42.'] : []), ...(hasRight ? ['34857 sayılı Kanun.'] : [])];
        assert.deepEqual(shown.slice(-notes.length), notes);
        assert.ok(!shown.some(text => /^_+$/.test(text)), String([hasLeft, hasRight]));
        assert.ok(shown.findIndex(text => text.startsWith('Sağ1')) > shown.findLastIndex(text => text.startsWith('Sol')));
    }
    // A line to sign on over small text in the right half isn't one of notes
    const signed = twoColumns(new PdfPage(), { to: 560 }).line(310, 700, 420, 700).text(310, 712, '1 nolu tanık', { size: 9 });
    assert.ok(!codes(await convert(signed)).includes('pdfFootnotes'));
});

// ---- Tables ----------------------------------------------------------------------------------------

test('two texts side by side in rows in a wide cell are a table in it', async () => {
    const claims = [['Teslim edilen işin sözleşmeye uygun', 'olduğunu ve eksik bulunmadığını', 'ileri sürmektedir.'], ['Ödemenin geciktiğini, bu nedenle', 'çalışmaya ara verildiğini bildirdi.'],
        ['Teminatın iade edilmediğini, bunun', 'sözleşmeye aykırı düştüğünü', 'belirtmektedir.'], ['Fiyat farkının hesaplanmadığını', 'bildirmiştir.']];
    const answers = [['Yalıtımın yapılmadığı, duvarda', 'çatlak oluştuğu sabittir.'], ['Ödemeler zamanında yapılmıştır.'],
        ['Teminat, eksik işler giderilene', 'kadar elde tutulur; bu husus', 'açıkça yazılıdır.'], ['Şartları gerçekleşmemiştir.']];
    const lead = ['Tarafların uyuşmazlık konusu kalemlere ilişkin beyanları karşılıklı', 'olarak yazılmıştır.'];
    const tail = ['Başkaca bir diyecekleri olmadığını beyan etmeleri üzerine tutanak', 'imza altına alınmıştır.'];
    for (const [hasLead, hasTail] of [[true, false], [false, true], [true, true]]) {
        const page = new PdfPage().text(72, 80, 'Toplantının özeti aşağıdadır.');
        let y = 140;
        page.text(77, 114, 'Konu', { size: 11 }).text(145, 114, 'Eksik işler', { size: 11 }).text(77, y, 'Beyanlar', { size: 11 });
        if (hasLead) {
            lead.forEach((line, i) => page.text(145, y + i * 14, line, { size: 11 }));
            y += 42;
        }
        claims.forEach((claim, i) => {
            claim.forEach((line, k) => page.text(145, y + k * 14, line, { size: 11 }));
            answers[i].forEach((line, k) => page.text(340, y + k * 14, line, { size: 11 }));
            y += Math.max(claim.length, answers[i].length) * 14 + 8;
        });
        if (hasTail) {
            tail.forEach((line, i) => page.text(145, y + 8 + i * 14, line, { size: 11 }));
            y += 28;
        }
        for (const at of [100, 122, y + 10]) page.line(72, at, 523, at);
        for (const x of [72, 140, 523]) page.line(x, 100, x, y + 10);
        const shown = texts((await convert(page)).elements).join(' ').replace(/ \/ (?=[İi])/g, ' ');
        const inner = `[${claims.map((claim, i) => `${claim.join(' ')} | ${answers[i].join(' ')}`).join(' || ')}]`;
        assert.ok(shown.includes(inner), shown);
        if (hasLead) assert.ok(shown.includes(lead.join(' ')) && shown.indexOf(lead.join(' ')) < shown.indexOf(inner));
        if (hasTail) assert.ok(shown.indexOf(tail.join(' ')) > shown.indexOf(inner));
    }
});

test('labels beside values that wrap keep them, though the lines stand evenly', async () => {
    const parties = [['DAVACI', ['Lale Örnek']], ['VEKİLİ', ['Av. Can Deneme']], ['DAVALI', ['Örnek Yapı Ltd. Şti., Zeytinli Mah. Deneme Sok.', 'No: 14/2 Burhaniye / Balıkesir']],
        ['KONU', ['Fazlaya ilişkin haklarımız saklı kalmak üzere tazminatın', 'faiziyle birlikte tahsili isteğidir']], ['TARİH', ['12.03.2021']]];
    for (const pitch of [13.4, 14, 15.18]) {
        for (const from of [2, 0]) {
            const page = new PdfPage();
            let y = 100;
            for (const [label, value] of parties.slice(from)) {
                page.text(72, y, label, { size: 11, font: 'B' }).text(182, y, ':', { size: 11 });
                value.forEach((line, i) => page.text(194, y + i * pitch, line, { size: 11 }));
                y += value.length * pitch;
            }
            const shown = texts((await convert(page)).elements).join('\n').replace(/[→|]| {2,}/g, ' ');
            for (const [label, value] of parties.slice(from)) assert.match(shown, new RegExp(`${label}\\s+:\\s+${value.join('\n').replace(/[./()]/g, '\\$&').replace(/\n/, '\\s+')}`), `${pitch} ${from}\n${shown}`);
        }
    }
});

test('a row in which nothing is written leaves the heading over the first line in the table', async () => {
    const rows = [['Kalem', 'Dönem', 'Adet', 'Bedel'], ['Boya', 'Mart', '4', '1.450,00'], [], ['Tesisat', 'Nisan', '2', '2.310,50'], ['Kapı', 'Mayıs', '3', '975,25'], ['Zemin', 'Haziran', '7', '4.120,75']];
    for (const all of [rows, [...rows.slice(0, 4), [], ...rows.slice(4)]]) {
        const page = new PdfPage().text(72, 80, 'Yapılan işler aşağıda gösterilmiştir.');
        all.forEach((row, i) => {
            const y = 120 + i * 18;
            row.forEach((text, k) => (k < 2 ? page.text([76, 200][k], y, text, { size: 11 }) : page.right([400, 518][k - 2], y, text, { size: 11 })));
            page.line(72, y + 5, 523, y + 5);
        });
        const [, table] = texts((await convert(page)).elements);
        assert.ok(table.startsWith('[Kalem | Dönem | Adet | Bedel || Boya'), table);
    }
});

test('a box filled by text with wide line spacing isn\'t reported as a tall row', async () => {
    const draw = isEmpty => {
        const page = new PdfPage();
        const end = isEmpty ? 200 : page.paragraph(118, prose('Çerçeve', 60), { left: 77, right: 518, leading: 20.7 }) - 20.7;
        if (isEmpty) page.text(77, 118, 'Kaşe ve imza');
        for (const y of [100, end + 10]) page.line(72, y, 523, y);
        for (const x of [72, 523]) page.line(x, 100, x, end + 10);
        page.paragraph(end + 50, prose('Metin', 60), { leading: 20.7 });
        return page;
    };
    assert.ok(!codes(await convert(draw(false))).includes('pdfTables'));
    assert.ok(codes(await convert(draw(true))).includes('pdfTables'));
});

test('borders drawn with curves that are straight make a table', async () => {
    const page = new PdfPage();
    const rows = [['Kiraya veren', 'Ad Soyad'], ['Kiracı', 'Örnek Ltd.'], ['Bedel', '42.500,00 TL']];
    const up = y => 841.89 - y;
    rows.forEach((row, i) => row.forEach((text, k) => {
        const [x0, x1, y0, y1] = [72 + k * 200, 272 + k * 200, 100 + i * 20, 120 + i * 20];
        page.text(x0 + 5, y1 - 6, text, { size: 11 });
        // Each side goes round its corners with curves that have no length
        const corner = (x, y) => `${x} ${up(y)} ${x} ${up(y)} ${x} ${up(y)} c`;
        page.raw(`q 1 w ${x0} ${up(y0)} m ${x1} ${up(y0)} l ${corner(x1, y0)} ${x1} ${up(y1)} l ${corner(x1, y1)} ${x0} ${up(y1)} l ${corner(x0, y1)} ` +
            `${x0} ${up(y1) + 5} ${x0} ${up(y1) + 9} ${x0} ${up(y0)} c S Q`);
    }));
    const parsed = await convert(page);
    assert.deepEqual(texts(parsed.elements), [`[${rows.map(row => row.join(' | ')).join(' || ')}]`]);
    assert.ok(!codes(parsed).includes('pdfDrawings'));
});

test('a row whose two words fill its narrow column at the page\'s end goes on over it', async () => {
    const xs = [72, 112, 212, 300];
    const draw = (end, start) => {
        const pages = [new PdfPage(), new PdfPage()];
        const put = (page, ys, [number, lines, amount]) => {
            const y = ys[ys.length - 1] + 12;
            if (number) page.text(xs[0] + 5, y, number, { size: 11 }).text(xs[2] + 5, y, amount, { size: 11 });
            lines.forEach((line, k) => page.text(xs[1] + 5, y + k * 13, line, { size: 11 }));
            ys.push(y - 6 + lines.length * 13);
        };
        const [first, second] = [[650], [72]];
        for (const number of ['1', '2', '3']) put(pages[0], first, [number, ['Örnek ödeme', 'açıklaması kira'], '1.250,00']);
        put(pages[0], first, ['4', [end], '4.250,00']);
        put(pages[1], second, ['', [start], '']);
        for (const number of ['5', '6', '7']) put(pages[1], second, [number, ['Örnek ödeme', 'açıklaması kira'], '5.250,00']);
        [first, second].forEach((ys, i) => {
            for (const y of ys) pages[i].line(xs[0], y, xs[3], y);
            for (const x of xs) pages[i].line(x, ys[0], x, ys[ys.length - 1]);
        });
        return pages;
    };
    const tableOf = async pages => Array.from((await convert(pages)).elements).find(({ type }) => type === 'table');
    const table = await tableOf(draw('Örnek ödeme', 'açıklaması kira'));
    assert.equal(table.rows.length, 7);
    assert.equal(textOf(table.rows[3].cells[1].paragraphs[0]), 'Örnek ödeme açıklaması kira');
    // Where the word had room, they are two entries
    assert.equal((await tableOf(draw('Bir ay', 'iki ay'))).rows.length, 8);
});

test('a row without a color over a table\'s bands reaches as far up as its own text', async () => {
    const rows = [['Gün', 'Yapılan iş', 'Bedel'], ['3 Mart', ['Depodaki rafların sökülmesi ve parçalarının kiracıya ait olan', 'depoya taşınması'], '4.445,50'], ['9 Mart', ['Kapı kilidinin değiştirilmesi'], '5.080,50'],
        ['2 Nisan', ['Zeminin kurutulması'], '5.715,50'], ['7 Mayıs', ['Elektrik sayacının yenilenmesi'], '6.350,50'], ['8 Mayıs', ['Oluğun onarımı'], '6.985,50']];
    const shown = own => `[${own.map(row => row.map(cell => [].concat(cell).join(' ')).join(' | ')).join(' || ')}]`;
    const xs = [76, 125, 469, 518];
    const draw = (lead, isPainted) => {
        const page = new PdfPage().text(76, 80, 'Davacı depoyu eski durumuna getirmiştir.', { size: 11 });
        lead.forEach((line, i) => page.text(76, 104 + i * 13.5, line, { size: 11 }));
        let y = 104 + lead.length * 13.5 - 11;
        rows.forEach((row, i) => {
            const height = Math.max(...row.map(cell => [].concat(cell).length)) * 13.5;
            if (isPainted(i)) xs.slice(1).forEach((x, k) => page.fill(xs[k], y, x, y + height, '0.93 0.93 0.93'));
            row.forEach((cell, k) => [].concat(cell).forEach((line, n) => page.text(xs[k] + 5, y + 11 + n * 13.5, line, { size: 11 })));
            y += height;
        });
        return page.text(76, y + 40, 'Belgeler ektedir.', { size: 11 });
    };
    for (const lead of [['Masraflar şunlardır:'], ['HARCAMALAR'], ['Kiralananın eski durumuna getirilmesi için yapılan ve makbuzları bulunan giderlerin', 'tamamı gün sırasıyla aşağıya çıkarılmıştır.']]) {
        assert.deepEqual(texts((await convert(draw(lead, i => i % 2 === 1))).elements), ['Davacı depoyu eski durumuna getirmiştir.', lead.join(' '), shown(rows), 'Belgeler ektedir.']);
    }
    // Under a heading without a color, the first row can be without one too, and higher than the others
    const found = texts((await convert(draw(['Masraflar şunlardır:'], i => i > 1 && i % 2 === 0))).elements);
    assert.ok(found.includes(shown(rows)), found.join('\n'));
});

test('columns of amounts at their right edges get their width from there', async () => {
    const rows = [['Yıl', 'Ağaç', 'Verim (kg)', 'Kayıp (%)'], ['2013 sezonu', '233', '4.753', '7,2'], ['2014 sezonu', '1.243', '6.599', '16,8'], ['2015 sezonu', '330', '13.418', '4,6']];
    const page = new PdfPage().text(72, 80, 'Yıllara göre verim aşağıdadır.');
    for (const y of [120, 140, 200]) page.line(72, y, 497, y);
    rows.forEach((row, i) => row.forEach((text, k) => (k === 0 ? page.text(77, 134 + i * 20 - (i > 0 ? 1 : 0), text, { size: 11 }) : page.right(192 + k * 100, 134 + i * 20 - (i > 0 ? 1 : 0), text, { size: 11 }))));
    const parsed = await convert(page);
    const table = Array.from(parsed.elements).find(({ type }) => type === 'table');
    assert.equal(table.rows.length, 4);
    const widths = Array.from(table.columnWidths || table.columns || []);
    assert.equal(widths.length, 4, Object.keys(table).join(' '));
    widths.forEach((width, i) => assert.ok(Math.abs(width - [125, 100, 100, 100][i]) <= 2, widths.join(' ')));
});

test('a table\'s edge drawn as dots for both cells at it is one line', async () => {
    const page = new PdfPage();
    const [xs, ys] = [[72, 160, 300, 440], [100, 120, 140]];
    const dots = (x0, y0, x1, y1, phase) => {
        const isAcross = y0 === y1;
        for (let at = (isAcross ? x0 : y0) + phase; at < (isAcross ? x1 : y1); at += 1.5) page.fill(isAcross ? at : x0, isAcross ? y0 : at, (isAcross ? at : x0) + 0.75, (isAcross ? y0 : at) + 0.75, '0.25 0.25 0.25');
    };
    const rows = [['Tarih', 'Açıklama', 'Tutar'], ['', 'TOPLAM', '2.249.360,07 TL']];
    rows.forEach((row, i) => row.forEach((text, k) => {
        // Each cell has its four edges
        dots(xs[k], ys[i], xs[k + 1], ys[i], 0);
        dots(xs[k], ys[i + 1], xs[k + 1], ys[i + 1], 0);
        dots(xs[k], ys[i], xs[k], ys[i + 1], 0);
        dots(xs[k + 1], ys[i], xs[k + 1], ys[i + 1], 0);
        page.text(xs[k] + 5, ys[i] + 14, text, { size: 11 });
    }));
    assert.deepEqual(texts((await convert(page)).elements), ['[Tarih | Açıklama | Tutar ||  | TOPLAM | 2.249.360,07 TL]']);
});

// ---- Lists ------------------------------------------------------------------------------------------

test('a line at the margin of the next page isn\'t the last item\'s, where the other items hang', async () => {
    const pages = [new PdfPage(), new PdfPage()];
    let y = pages[0].paragraph(90, prose('Metin', 400), { leading: 16 }) + 8;
    for (const mark of ['A.', 'B.', 'C.']) y = pages[0].text(80, y, mark).paragraph(y, prose(`Başlık${mark[0]}`, 20), { left: 94, leading: 16 }) + 6;
    // The next word has no room after it
    const last = 'Bu nedenle davalı taraf süresinde ödeme yapmamış ve teslimden kaçınmıştır.';
    pages[0].text(80, y, 'D.').text(94, y, last);
    pages[1].text(72, 90, 'Saygılarımla arz ederim.').text(400, 130, 'Davacı Vekili');
    const shown = texts((await convert(pages)).elements);
    assert.ok(shown.includes('Saygılarımla arz ederim.'), shown.slice(-4).join('\n'));
});

// ---- Columns ---------------------------------------------------------------------------------------

const SIDES = [{ left: 70, right: 290, size: 10, leading: 12, justify: true }, { left: 304, right: 524, size: 10, leading: 12, justify: true }];
const orderOf = async (page, names) => {
    const shown = texts((await convert(page)).elements).join('\n');
    const places = names.map(name => shown.indexOf(name));
    assert.ok(!places.includes(-1), `${names[places.indexOf(-1)]}\n${shown}`);
    return names.filter((_, i) => i > 0 && places[i] < places[i - 1]);
};

test('a gap both columns have above their headings at one height ends no columns', async () => {
    const sheet = new PdfPage();
    sheet.paragraph(100, prose('Giriş', 30), { size: 11, leading: 13 });
    const heading = (side, y, name) => sheet.text(SIDES[side].left + 30, y, name, { size: 10, font: 'B' });
    heading(0, 180, 'Birinci Başlık');
    sheet.paragraph(197, prose('Birinci', 40), SIDES[0]);
    // (Drawn as programs do, each column to its foot)
    const foot = new PdfPage().paragraph(197, prose('Üçüncü', 48), SIDES[1]);
    heading(0, foot + 14, 'İkinci Başlık');
    sheet.paragraph(foot + 30, prose('İkinci', 50), SIDES[0]);
    heading(1, 180, 'Üçüncü Başlık');
    sheet.paragraph(197, prose('Üçüncü', 48), SIDES[1]);
    heading(1, foot + 30, 'Dördüncü Başlık');
    sheet.paragraph(foot + 42, prose('Dördüncü', 55), SIDES[1]);
    assert.deepEqual(await orderOf(sheet, ['Giriş', 'Birinci Başlık', 'İkinci Başlık', 'Üçüncü Başlık', 'Dördüncü Başlık']), []);
});

test('a heading over the right column that starts a little higher than the left one stays over it', async () => {
    for (const lower of [4, 10, 16]) {
        const page = new PdfPage();
        page.text(70, 100, prose('Giriş', 13), { size: 11 });
        page.text(304, 157, 'Sağ Başlık', { size: 10, font: 'B' });
        page.paragraph(174 + lower, prose('Sağdaki', 80), SIDES[1]);
        page.text(70, 174, 'Sol Başlık', { size: 10, font: 'B' });
        page.paragraph(190 + lower, prose('Soldaki', 85), SIDES[0]);
        assert.deepEqual(await orderOf(page, ['Giriş', 'Sol Başlık', 'Soldaki', 'Sağ Başlık', 'Sağdaki']), [], String(lower));
    }
});

test('a list in one column beside prose in the other is read down, not across', async () => {
    const page = new PdfPage();
    page.paragraph(100, prose('Giriş', 30), { size: 11, leading: 13 });
    ['a) Tapu kaydı', 'b) İmza sirküleri (aslı gibidir)', 'c) Tanık listesi, banka dekontu', 'd) Bilirkişi raporu', 'e) İhtarname sureti', 'f) Keşif tutanağı', 'g) Nüfus kaydı', 'h) Vekâletname']
        .forEach((item, i) => page.text(82, 160 + i * 14.4, item, { size: 10 }));
    page.paragraph(160, prose('Sağdaki', 80), SIDES[1]);
    assert.deepEqual(await orderOf(page, ['Giriş', 'a) Tapu', 'd) Bilirkişi', 'h) Vekâletname', 'Sağdaki']), []);
});

test('three narrow columns of large type are columns, also with lines between them', async () => {
    for (const isRuled of [false, true]) {
        const page = new PdfPage();
        ['Bir', 'İki', 'Üç'].forEach((name, i) => {
            const [left, right] = [70 + i * 157, 211 + i * 157];
            page.paragraph(80 + i * 3, prose(name, 62), { left, right, leading: 13.5, justify: true });
            if (isRuled && i > 0) page.line(left - 8, 70, left - 8, 420);
        });
        const parsed = await convert(page);
        assert.equal(Array.from(parsed.elements).filter(({ type }) => type === 'table').length, 0);
        const shown = texts(parsed.elements).join(' ');
        for (const name of ['Bir', 'İki', 'Üç']) assert.ok(shown.includes(prose(name, 62).split(' ').slice(0, 40).join(' ')), `${isRuled} ${name}\n${shown}`);
    }
});

test('a sentence that goes on at the top of the next column shows two short ones', async () => {
    const page = new PdfPage().text(72, 94, 'A) Tahliye Taahhüdü', { font: 'B' }).text(72, 121, 'B) Genel Hükümler', { font: 'B' });
    page.text(125, 143, 'ii.').text(161, 143, 'Tanık tarafından ödenen').text(161, 163, 'kalan bedelin').right(161 + widthOf('Tanık tarafından ödenen', 12), 163, 'tamamı');
    page.text(401, 85, 'banka').right(523, 85, 'kayıtlarına göre').text(401, 106, 'yönünden').right(523, 106, 'yapılan istem').text(401, 126, 'yerindedir.');
    assert.deepEqual(await orderOf(page, ['A) Tahliye', 'B) Genel', 'Tanık tarafından', 'tamamı', 'banka', 'yönünden', 'yerindedir.']), []);
    // A value beside a label of several lines isn't the next column
    const form = new PdfPage().text(72, 94, 'Davalının').text(72, 108, 'tahliye nedeni').text(300, 94, 'ihtiyaç').text(300, 122, 'Tarih yazılmamıştır.');
    assert.equal(texts((await convert(form)).elements)[0].replace('→', ' ').split(' ').slice(0, 2).join(' '), 'Davalının ihtiyaç');
});

test('the last page of a text in three columns is read in them', async () => {
    const columns = [[72, 281], [317, 526], [561, 770]];
    const pages = [0, 1].map(() => new PdfPage({ size: [842, 595] }));
    columns.forEach(([left, right], i) => pages[0].paragraph(80, prose(`Dolu${i}`, 150), { left, right, size: 13, leading: 20, justify: true }));
    pages[1].paragraph(85, prose('Son0', 50), { left: 72, right: 281, size: 13, leading: 20.2, justify: true });
    let y = pages[1].paragraph(85, prose('Son1', 28), { left: 317, right: 526, size: 13, leading: 20.2, justify: true });
    pages[1].text(333, y + 14, '7. KİRA BEDELİ', { size: 13, font: 'B' }).paragraph(y + 31, prose('Kira1', 12), { left: 317, right: 526, size: 13, leading: 20.2, justify: true });
    y = pages[1].paragraph(85, prose('Son2', 12), { left: 561, right: 770, size: 13, leading: 20.2, justify: true });
    [['Kiracı adına düzenlenen', 'vergi levhası;'], ['Tapu kaydı (aslıdır);'], ['Kiracıya ait güncel nüfus', 'kaydı örneği;']].forEach((item, i) => {
        pages[1].text(582, y + 10 + i * 50, '-', { size: 13 });
        item.forEach((line, k) => pages[1].text(597, y + 10 + i * 50 + k * 20.2, line, { size: 13 }));
    });
    assert.deepEqual(await orderOf(pages, ['Dolu0', 'Dolu1', 'Dolu2', 'Son0', 'Son1', '7. KİRA', 'Kira1', 'Son2', 'Kiracı adına', 'Tapu', 'kaydı örneği;']), []);
});

test('a title in the middle of a page of three columns stands before all of them', async () => {
    const page = new PdfPage({ size: [870, 595] });
    page.text(85, 31, 'Ref: 711-45', { size: 9 }).right(785, 31, 'Örnek Un Değirmenleri A.Ş.', { size: 9 });
    page.text(435 - widthOf('ÖRNEK BÜLTEN', 12) / 2, 68, 'ÖRNEK BÜLTEN', { size: 12 });
    [[85, 309], [323, 547], [561, 785]].forEach(([left, right], i) => page.paragraph(101, prose(`Sütun${i}`, 45), { left, right, size: 10, leading: 13, justify: true }));
    const parsed = await convert(page);
    // Small, and near the paper's edge: the page's header
    assert.match(texts(parsed.header)[0], /^Ref: 711-45→Örnek Un/);
    const shown = texts(parsed.elements);
    assert.equal(shown[0], 'ÖRNEK BÜLTEN');
    assert.deepEqual(shown.slice(1).map(text => text.split(' ')[0]), ['Sütun0', 'Sütun1', 'Sütun2']);
});

test('a numbered list beside prose is a column of its own, with its numbers', async () => {
    const page = new PdfPage();
    page.paragraph(110, prose('Sol', 130), { left: 72, right: 285, size: 12, leading: 20, justify: true });
    let y = 101;
    for (let i = 1; i <= 9; i++) {
        page.text(330, y, `${i})`, { size: 12 });
        y = page.paragraph(y, prose(`Madde${i}`, i % 3 === 0 ? 8 : 3), { left: 365, right: 523, size: 12, leading: 20 });
    }
    const found = texts((await convert(page)).elements);
    for (let i = 1; i <= 9; i++) assert.ok(found.some(text => text.startsWith(`${i})→Madde${i} `)), `${i}\n${found.join('\n')}`);
    assert.ok(found[0].startsWith('Sol ') && found[0].endsWith(' sonu.'), found.join('\n'));
});

test('a title that begins at the edge of the second of three columns stands before all of them', async () => {
    const page = new PdfPage().centered(80, 'YENİ KİRA SÖZLEŞMESİ', { size: 14, font: 'B' });
    [[72, 205, 120], [231, 364, 144], [390, 523, 36]].forEach(([left, right, count], i) =>
        page.paragraph(102, prose(`Sütun${i + 1}`, count), { left, right, size: 10, leading: 13 }));
    assert.deepEqual(await orderOf(page, ['YENİ KİRA SÖZLEŞMESİ', 'Sütun1', 'Sütun2', 'Sütun3']), []);
});

test('the last paragraph of the first column is no heading of the table under both', async () => {
    const page = new PdfPage();
    // It stands level with the end of the second column, twice as near to the text above it as to the table
    page.paragraph(100, prose('Soldaki', 130), { left: 56, right: 290, size: 10, leading: 13 });
    const lines = page.operators.filter(line => / Tj/.test(line)).length;
    const foot = 100 + (lines - 1) * 13 + 20;
    page.text(56, foot, 'Kalan bedel ödenmemiştir.', { size: 10 });
    for (let i = 0; i <= lines; i++) page.text(313, 100 + i * 13, i === 0 ? 'Sağdaki taraf teslim tanık belge kayıtlı' : i < lines ? 'dava kusur teslim tanık belge kayıtlıdır' : 'karar sonu.', { size: 10 });
    [['Kalem', 'Tutar'], ['Boya', '1.250'], ['Cam', '340']].forEach((cells, i) =>
        cells.forEach((text, k) => page.text([56, 486][k], foot + 40 + i * 20, text, { size: 10, font: i === 0 ? 'B' : 'T' })));
    assert.deepEqual(await orderOf(page, ['Soldaki', 'Kalan bedel', 'Sağdaki', 'karar sonu.', 'Kalem', 'Tutar', 'Boya']), []);
});

test('a full last line under a table goes on at the top of the next column, beside a heading at its foot', async () => {
    const page = new PdfPage();
    const [left, right] = SIDES;
    const middle = page.paragraph(100, `değerlendirildiğinde ${prose('sözleşme', 50)}`, right);
    page.text(304, middle + 24, 'İspat Yükü', { size: 10, font: 'B' });
    // Under the texts, the last line of the first column and a heading of the second stand level
    const last = page.paragraph(middle + 38, prose('Sağdaki', 60), right) + 24;
    page.text(304, last, 'Tanık Anlatımları', { size: 10, font: 'B' });
    page.paragraph(100, prose('Soldaki', 70), left);
    [['Kalem', 'Tutar'], ['Boya', '1.250'], ['Cam', '340']].forEach((cells, i) => {
        cells.forEach((text, k) => page.text([74, 230][k], last - 66 + i * 18, text, { size: 9 }));
        page.line(70, last - 60 + i * 18, 290, last - 60 + i * 18);
    });
    page.text(70, last, 'Tanık raporu ile birlikte belgelerin de yeniden', { size: 10 });
    assert.deepEqual(await orderOf(page, ['Soldaki', 'Kalem', 'de yeniden', 'değerlendirildiğinde', 'İspat Yükü', 'Sağdaki', 'Tanık Anlatımları']), []);
});

test('signatures under two columns, at their edges, stay side by side', async () => {
    for (const address of ['', ', Deneme Mahallesi Misal Caddesi 5']) {
        const page = new PdfPage();
        const foot = Math.max(...SIDES.map((side, i) => page.paragraph(100, prose(i ? 'Sağdaki' : 'Soldaki', i ? 86 : 80), side)));
        [['KİRAYA VEREN', `Ali Örnek${address}`, '(imza)'], ['KİRACI', `Oya Deneme${address}`, '(imza)']].forEach((lines, side) => lines.forEach((text, i) =>
            page.text(SIDES[side].left, foot + 30 + i * 14, text, { size: 10, font: i === 0 ? 'B' : 'T' })));
        assert.deepEqual(await orderOf(page, ['Soldaki', 'Sağdaki', 'KİRAYA VEREN', 'KİRACI', 'Ali Örnek', 'Oya Deneme']), [], address);
    }
});

test('a date over the right one of two columns stands before both', async () => {
    const page = new PdfPage();
    page.text(SIDES[1].left, 80, 'Tarih: 05.03.2025', { size: 10 });
    SIDES.forEach((side, i) => page.paragraph(105, prose(i ? 'Sağdaki' : 'Soldaki', 80), side));
    assert.deepEqual(await orderOf(page, ['Tarih: 05.03.2025', 'Soldaki', 'Sağdaki']), []);
});

test('the lines between three columns are the columns\', though headings and short paragraphs stand in them', async () => {
    const page = new PdfPage();
    [[72, 205], [231, 364], [390, 523]].forEach(([left, right], i) => {
        const at = { left, right, size: 10, leading: 13 };
        let y = 100;
        for (let k = 1; k < 5; k++) {
            page.text(left, y, `Başlık ${i + 1}${k}`, { size: 10, font: 'B' });
            y = page.paragraph(y + 14, prose(`Sütun${i + 1}n${k}`, 24 + (i + k) % 3 * 3), at) + 9 + i;
        }
    });
    page.line(218, 90, 218, 420).line(377, 90, 377, 420);
    assert.deepEqual(await orderOf(page, ['Başlık 11', 'Sütun1n1', 'Sütun1n4', 'Başlık 21', 'Sütun2n4', 'Başlık 31', 'Sütun3n4']), []);
});

// ---- Near what the rules above are for -------------------------------------------------------------

test('a list whose items go back to the margin keeps them whole after one whose items hang', async () => {
    const page = new PdfPage();
    let y = 100;
    for (const i of [1, 2, 3]) y = page.paragraph(y, `${i}. ${prose(`Asılı${i}`, 24)}`, { hanging: 20, leading: 15 });
    y = page.paragraph(y + 20, prose('Ara', 30), { leading: 15 }) + 10;
    // The first line of the item is full, and ends with a sentence
    const [first, next] = ['1. Kiracı evi özenle kullanmış ve bütün bedelleri her ay zamanında bankaya ödemiştir.', 'Bunu gösteren belgeler ektedir ve asılları istenirse sunulur.'];
    page.text(72, y, first).text(72, y + 15, next);
    page.text(72, y + 30, '2. Son madde.');
    assert.ok(Math.abs(72 + widthOf(first, 12) - 523) < 25);
    assert.ok(texts((await convert(page)).elements).some(text => text.replace(/→/g, ' ') === `${first} ${next}`));
});

test('footnotes are found where a stamp or a heading stands further to the left', async () => {
    for (const add of [page => page.text(30, 815, 'Bu belge elektronik imzalıdır.', { size: 8 }), page => page.text(40, 70, 'I. AÇIKLAMALAR', { font: 'B' })]) {
        const page = fullPage('Birinci', { to: 560 }).text(72, 620, 'Bildirim yazılı yapılır.').text(72 + widthOf('Bildirim yazılı yapılır.', 12), 616, '1', { size: 7 });
        page.line(72, 700, 190, 700).text(72, 712, '1', { size: 10 }).text(89, 712, 'Örnek eser, sayfa kırk bir.', { size: 10 });
        const parsed = await convert([add(page), fullPage('İkinci', { to: 300 })]);
        assert.ok(codes(parsed).includes('pdfFootnotes'));
        assert.match(texts(parsed.elements).pop(), /Örnek eser, sayfa kırk bir\.$/);
    }
});

test('a footnote under two columns can fill the page\'s width, or go on under the second', async () => {
    const wide = 'Bütün sayfaya yayılan bir dipnot metni burada uzunca yer alır ve sütunları aşarak sağ kenara kadar gider.';
    const first = twoColumns(new PdfPage(), { to: 600 }).line(72, 700, 190, 700).text(72, 709, '1', { size: 5 }).text(75, 712, wide, { size: 9 });
    assert.equal(texts((await convert([first, fullPage('Son', { to: 200 })])).elements).pop(), `1${wide}`);
    const page = twoColumns(new PdfPage()).line(72, 720, 136, 720).text(72, 729, '1', { size: 5 }).text(75, 732, 'Bu not sol sütunun altında başlar ve sonra', { size: 9 });
    page.line(310, 720, 374, 720).text(310, 732, 'sağdakinin altında biter.', { size: 9 }).text(310, 740, '2', { size: 5 }).text(313, 743, 'İkinci not.', { size: 9 });
    const shown = texts((await convert([page, fullPage('Son', { to: 200 })])).elements).join(' ');
    assert.match(shown, /1Bu not sol sütunun altında başlar ve sonra sağdakinin altında biter\. 2İkinci not\.$/);
});

test('a large number over a heading, or on pages that end early, is a part\'s', async () => {
    const headed = [1, 2, 3].map(i => fullPage(`S${i}n`, { from: 110 }).centered(60, String(i), { size: 16 }).centered(84, ['Giriş', 'Olaylar', 'Sonuç'][i - 1], { size: 14 }));
    const short = [1, 2, 3].map(i => fullPage(`S${i}n`, { from: 140, to: 300 }).text(72, 60, String(i), { size: 16 }));
    for (const pages of [headed, short]) {
        const parsed = await convert(pages);
        assert.ok(!parsed.pageNumber);
        assert.deepEqual(texts(parsed.elements).filter(text => /^\d$/.test(text)), ['1', '2', '3']);
    }
});

test('a border of which half is clipped away is as thick as what shows', async () => {
    const page = new PdfPage().text(80, 115, 'Kiracı').text(210, 115, 'Örnek');
    // Drawn on the frame's edge, 2 points wide, and only its inside shows
    for (const [x0, x1] of [[72, 200], [200, 400]]) page.raw(`q ${x0} 712 ${x1 - x0} 30 re W n 2 w 0 G ${x0} 742 m ${x1} 742 l S ${x0} 712 m ${x1} 712 l S ${x0} 712 m ${x0} 742 l S ${x1} 712 m ${x1} 742 l S Q`);
    const [table] = (await convert(page)).elements.filter(({ type }) => type === 'table');
    assert.deepEqual(Array.from(table.rows[0].cells, ({ borders }) => borders.top.size), [8, 8]);
});

test('rows without lines between them stay rows over a total that has nothing at the left', async () => {
    const page = new PdfPage();
    page.text(98, 100, 'Tarih', { size: 9 }).text(226, 100, 'Açıklama', { size: 9 }).text(361, 100, 'Belge No', { size: 9 }).text(458, 100, 'Tutar', { size: 9 }).line(70, 115, 524, 115);
    const rows = [['05.10.2019', 'Örnek bakım - sicil gazetesi', 'C-4929', '34.999,02 TL'], ['11.08.2023', 'Baskı ve cilt - tapu kaydı', 'F-6620', '13.165,12 TL'], ['24.11.2025', 'Aidat borcu', 'B-5007', '20.314,85 TL'], ['21.10.2019', 'Kira alacağı - mesaj dökümü', 'A-6840', '1.539.356,60 TL'], ['25.04.2022', 'Tedavi gideri', 'F-4006', '440.195,81 TL'], ['17.10.2025', 'Tedavi gideri - vergi levhası', 'C-4400', '330,69 TL'], ['08.09.2023', 'Kira alacağı - keşif tutanağı', 'A-2885', '674,99 TL'], ['', '', ' TOPLAM', '32.981,46 TL']];
    rows.forEach((cells, i) => cells.forEach((text, k) => text && page.text(k === 3 ? 494 - widthOf(text, 9) : [76, 153, 366][k], 131 + i * 30, text.trim(), { size: 9 })));
    const parsed = await convert(page);
    assert.ok(texts(parsed.elements).some(text => /05\.10\.2019.*C-4929.*34\.999,02/.test(text)), texts(parsed.elements).join(' / '));
});

test('a note and a heading between two tables ruled under their rows stay between them', async () => {
    const page = new PdfPage();
    const row = (y, cells, xs, options) => cells.forEach((text, k) => page.text(xs[k], y, text, { size: 9, ...options }));
    row(100, ['Ay', 'Ödenen', 'Ödenecek', 'Fark'], [106, 220, 342, 481], { font: 'B' });
    page.line(50, 104, 545, 104);
    for (let i = 0; i < 9; i++) {
        row(113 + i * 12, [`Ekim 20${10 + i}`, `20.33${i},26`, `31${i},48`, `38.11${i},03`], [54, 250, 385, 502]);
        if (i < 8) page.line(50, 116 + i * 12, 545, 116 + i * 12);
    }
    page.text(50, 223, '* Tutarlara vergi dâhil değildir.', { size: 9 }).text(50, 249, '2- ÖRNEK BAŞLIK', { size: 12.5, font: 'B' });
    row(270, ['Tarih', 'Açıklama', 'Belge No', 'Tutar'], [54, 140, 357, 438], { font: 'B' });
    page.line(50, 277, 545, 277);
    for (let i = 0; i < 7; i++) {
        row(290 + i * 19, [`1${i}.08.2025`, 'Baskı ve cilt', `B-653${i}`, `22.20${i},93`], [54, 140, 379, 468]);
        page.line(50, 296 + i * 19, 545, 296 + i * 19);
    }
    const parsed = await convert(page);
    const kinds = texts(parsed.elements);
    const outside = Array.from(parsed.elements).filter(({ type }) => type === 'paragraph').length;
    assert.equal(parsed.elements.filter(({ type }) => type === 'table').length, 2, kinds.join(' / '));
    assert.ok(outside > 1 && kinds.some(text => text === '2- ÖRNEK BAŞLIK'), kinds.join(' / '));
    const [first] = parsed.elements.filter(({ type }) => type === 'table');
    assert.equal(first.rows.length, 10);
});

test('the number of an item under a heading in bold stays with its text, though that starts in bold', async () => {
    const page = new PdfPage();
    page.text(72, 90, '6098 sayılı TBK, 6100 sayılı HMK ve ilgili mevzuat.');
    page.text(93, 122, '3. BÖLÜM: Hukuki Deliller', { font: 'B' });
    page.text(72, 136, '1)').text(93, 136, 'Epikriz', { font: 'B' }).text(93 + widthOf('Epikriz ', 12), 136, 'raporu ve ekleri;');
    page.text(72, 157, '2)').text(93, 157, '10-09-2017 tarihli kira sözleşmesi;');
    page.text(72, 178, '3)').text(93, 178, 'Mesaj dökümü;');
    const all = texts((await convert(page)).elements);
    assert.ok(all.some(text => /^1\).*Epikriz/.test(text)), all.join('\n'));
    assert.ok(all.includes('3. BÖLÜM: Hukuki Deliller'), all.join('\n'));
});

test('a date with its text beside it starts an entry right under the last line of a paragraph', async () => {
    const page = new PdfPage();
    let y = page.paragraph(90, prose('Metin', 70), { size: 11, leading: 13 });
    // The date had no room after it
    const last = 'Muhasebe yetkilisi geçici kabul eksiklerini gerekli özeni göstererek onarmıştır.1';
    page.text(72, y, last, { size: 11, wordSpacing: (470 - 72 - widthOf(last, 11)) / 8 });
    for (const date of ['22.06.2008', '04.01.2009', '15.08.2010']) {
        y += 13;
        page.text(72, y, date, { size: 11 });
        y = page.paragraph(y, prose(`Olay${date.slice(-2)}`, 40), { left: 150, size: 11, leading: 13 }) - 13;
    }
    const all = texts((await convert(page)).elements);
    assert.ok(all.some(text => /^22\.06\.2008\s*→?\s*Olay08/.test(text)), all.map(text => text.slice(-60)).join('\n'));
});
