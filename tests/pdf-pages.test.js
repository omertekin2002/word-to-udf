const { test } = require('node:test');
const assert = require('node:assert/strict');
const { PdfPage, buildPdf, convertPdf, widthOf } = require('./helpers/pdf');
const { loadConverter } = require('./helpers');

// What stands around the text of a PDF's pages, and how it runs on over them: drawn lines at the
// pages' edges, letterheads right against the text, page numbers in tables and margins, columns of
// unlike length, tables and boxes cut by the page's end

const textOf = paragraph => paragraph.runs.map(run => (run.type === 'tab' ? '→' : run.type === 'image' ? '[image]' : run.text)).join('');
/** The texts of the elements in order, tables as [cell | cell], empty lines left out */
const texts = elements => Array.from(elements || [], element => {
    if (element.type === 'pageBreak') return '<break>';
    if (element.type !== 'table') return textOf(element);
    return `[${Array.from(element.rows, row => Array.from(row.cells, cell => Array.from(cell.paragraphs, textOf).join(' / ')).join(' | ')).join(' || ')}]`;
}).filter(text => text !== '');
const codes = parsed => Array.from(parsed.findings, ({ code }) => code);
const examples = (parsed, code) => Array.from((parsed.findings.find(entry => entry.code === code) || { occurrences: [] }).occurrences, ({ example }) => example);

const WORDS = ('dava sözleşme taraf ödeme fesih ihtar belge tanık rapor karar kayıt teslim kusur zarar bedel süre talep cevap delil ortak ' +
    'şirket vekil madde hüküm kurul genel').split(' ');
/** A sentence of `count` words that begins with its name, another one for each name */
const prose = (name, count = 60) => {
    let seed = [...name].reduce((value, letter) => (value * 31 + letter.codePointAt(0)) % 1009, 7);
    return [name, ...Array.from({ length: count - 2 }, (_, i) => WORDS[(seed = (seed * 7 + i + 3) % 1009) % WORDS.length]), 'sonu.'].join(' ');
};

/** Running text set justified between left and right (or ragged): draws lines from `y` down to `bottom` and gives back the words left */
function run(page, words, y, bottom, { left = 72, right = 523, leading = 16, size = 12, indent = 0, isRagged = false } = {}) {
    let isFirst = true;
    for (; y <= bottom && words.length > 0; y += leading) {
        const start = left + (isFirst ? indent : 0);
        const line = [];
        while (words.length > 0 && widthOf([...line, words[0]].join(' '), size) <= right - start) line.push(words.shift());
        page.text(start, y, line.join(' '), { size, wordSpacing: !isRagged && line.length > 1 && words.length > 0 ? (right - start - widthOf(line.join(' '), size)) / (line.length - 1) : 0 });
        isFirst = false;
    }
    return y;
}

/** Pages of one running paragraph, each with what `extra` draws on it */
function runningPages(count, extra, { top = 90, bottom = 760, length = 1500, ...set } = {}) {
    const words = prose('Başlangıç', length).split(' ');
    return Array.from({ length: count }, (_, i) => {
        const page = new PdfPage();
        extra(page, i);
        run(page, words, top, bottom, set);
        return page;
    });
}

// ---- Headers and footers -------------------------------------------------------------------------

test('the line over a footer goes with it, however close the text comes on some pages', async () => {
    for (const gap of [8, 12, 16, 20, 30]) {
        // Two full pages and a short one: only there the line has room
        const pages = runningPages(3, page => page.line(72, 762 + gap, 523, 762 + gap).text(72, 776 + gap, 'Örnek Hukuk Bürosu, Örnek Cad. No: 5', { size: 9 }), { bottom: 762, length: 1300 });
        const { parsed } = await convertPdf(buildPdf(pages));
        assert.equal(texts(parsed.elements).length, 1, `${gap}: ${texts(parsed.elements).map(text => text.slice(0, 30))}`);
        const footer = texts(parsed.footer);
        assert.match(footer[0], /^_{60,}$/);
        assert.deepEqual(footer.slice(1), ['Örnek Hukuk Bürosu, Örnek Cad. No: 5']);
        assert.ok(!codes(parsed).includes('pdfDrawings') && !codes(parsed).includes('pdfVaryingHeaders'));
    }
});

test('the line over a footer is one, on a page of small type as on the others', async () => {
    const footer = page => page.line(72, 776, 523, 776).text(72, 790, 'Suret', { size: 10 });
    const small = footer(new PdfPage());
    run(small, prose('Küçük', 1100).split(' '), 80, 762, { size: 10, leading: 13 });
    const large = footer(new PdfPage());
    large.paragraph(80, prose('Büyük'));
    const { parsed } = await convertPdf(buildPdf([small, large]));
    assert.ok(!texts(parsed.elements).some(text => /_|Suret/.test(text)));
    assert.equal(texts(parsed.footer).length, 2);
});

test('a header and footer that only the second of two pages shows are out of the sentence that runs over the page', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    const words = prose('Başlangıç', 600).split(' ');
    run(first, words, 86, 760);
    second.text(72, 40, 'ÖRNEK BAROSU', { size: 9 }).text(480, 40, 'GİZLİ', { size: 9 });
    run(second, words, 86, 760);
    second.line(72, 790, 523, 790).text(72, 803, 'Örnek Cad. No: 5', { size: 9 }).text(517, 803, '2', { size: 9 });
    const { parsed } = await convertPdf(buildPdf([first, second]));
    assert.deepEqual(texts(parsed.elements), [prose('Başlangıç', 600)]);
    assert.deepEqual(texts(parsed.header), ['ÖRNEK BAROSU→GİZLİ']);
    assert.match(texts(parsed.footer)[0], /^_{60,}$/);
    assert.deepEqual(texts(parsed.footer).slice(1), ['Örnek Cad. No: 5']);
    assert.ok(parsed.pageNumber);
    assert.ok(codes(parsed).includes('pdfPageNumberWritten') && examples(parsed, 'pdfVaryingHeaders').some(text => text.startsWith('ÖRNEK BAROSU')));
});

test('the first page of two keeps what only it shows, and the second a heading at its text\'s own margin', async () => {
    const draw = (firstTop, atTop, y) => {
        const [first, second] = [new PdfPage(), new PdfPage()];
        run(first, prose('Başlangıç', 400).split(' '), firstTop, 760);
        second.text(72, y, atTop);
        run(second, prose('Devam', 100).split(' '), y + 40, 760);
        return convertPdf(buildPdf([first, second]));
    };
    // One that starts lower down, as after empty lines, and the next with a heading at the top
    for (const top of [86, 140]) {
        const { parsed } = await draw(top, 'DELİLLER', 84);
        assert.equal(parsed.header, null);
        assert.ok(texts(parsed.elements).includes('DELİLLER'));
    }
    const letterhead = new PdfPage().text(72, 40, 'Örnek Hukuk Bürosu', { size: 9 });
    const words = prose('Başlangıç', 600).split(' ');
    run(letterhead, words, 86, 760);
    const next = new PdfPage();
    run(next, words, 86, 760);
    const { parsed } = await convertPdf(buildPdf([letterhead, next]));
    assert.equal(parsed.header, null);
    assert.equal(texts(parsed.elements)[0], 'Örnek Hukuk Bürosu');
});

test('the first line of a page whose top margin is narrower than its side margins is no header', async () => {
    const isKept = async (pages, first, what) => {
        const { parsed } = await convertPdf(buildPdf(pages));
        assert.equal(parsed.header, null, what);
        assert.ok(texts(parsed.elements).includes(first), what);
        assert.ok(!codes(parsed).includes('pdfHeadersFooters'), what);
    };
    // The first page's title comes after an empty line or some space, the second begins with a short paragraph
    for (const [y, left] of [[47, 85], [54, 85], [67, 71]]) {
        for (const line of ['DELİLLER', 'Gereğini saygıyla arz ederim.', '5. Belgeler dosyadadır.']) {
            for (const space of [28, 34, 52]) {
                const [first, second] = [new PdfPage(), new PdfPage()];
                let at = y + 26;
                for (const name of ['Bir', 'İki', 'Üç', 'Dört']) at = run(first, prose(name, 90).split(' '), at, 760, { left, right: 595 - left }) + 12;
                run(second, prose('Devam', 80).split(' '), y + space, 760, { left, right: 595 - left });
                await isKept([first, second.text(left, y, line)], line, `${y} ${left} ${line} ${space}`);
            }
        }
    }
    // Small type that the text follows as closely as a quotation
    const words = prose('Başlangıç', 600).split(' ');
    const pages = [new PdfPage(), new PdfPage().text(72, 62, 'Örnek alıntı küçük harfle.', { size: 9.5 })];
    for (const page of pages) run(page, words, 86, 760);
    await isKept(pages, 'Örnek alıntı küçük harfle.', 'small');
    // An item or a clause, however near to the edge, and a note under the text
    for (const line of ['MADDE 5 - Süre', '2. Tanık dinlenmesini,', 'b) Bilirkişi incelemesini']) {
        const own = prose('Başlangıç', 600).split(' ');
        const both = [new PdfPage(), new PdfPage().text(72, 45, line, { size: 11 })];
        for (const page of both) run(page, own, 86, 760);
        assert.equal((await convertPdf(buildPdf(both))).parsed.header, null, line);
    }
    const noted = new PdfPage().text(72, 803, '(*) Karar kesinleşmemiştir.', { size: 9 });
    run(noted, prose('Başlangıç', 150).split(' '), 86, 760);
    assert.equal((await convertPdf(buildPdf([noted]))).parsed.footer, null);
    // A date or a mark in small type at the top of a petition
    for (const [y, left] of [[52, 71], [65, 71], [65, 85]]) {
        const page = new PdfPage().right(595 - left, y, 'Tarih: 01.02.2024', { size: 9 }).centered(y + 45, 'SULH HUKUK MAHKEMESİNE', { font: 'B' });
        run(page, prose('Başlangıç', 150).split(' '), y + 80, 760, { left, right: 595 - left });
        await isKept([page], 'Tarih: 01.02.2024', `${y} ${left}`);
    }
});

test('a header of two lines at the usual place is one on a single page, and on the second of two', async () => {
    const header = page => page.text(72, 44, 'Örnek Hukuk Bürosu', { size: 9 }).text(72, 55, 'Örnek Cad. No: 5', { size: 9 });
    const single = header(new PdfPage());
    run(single, prose('Başlangıç', 150).split(' '), 86, 760);
    const words = prose('Başlangıç', 600).split(' ');
    const [first, second] = [new PdfPage(), header(new PdfPage())];
    run(first, words, 86, 760);
    run(second, words, 86, 760);
    // Very small type, a little further from the edge than any other
    const low = new PdfPage();
    run(low, prose('Başlangıç', 150).split(' '), 110, 700);
    const { parsed: address } = await convertPdf(buildPdf([low.text(72, 801.7, 'Örnek Cad. No: 5', { size: 7.5 })]));
    assert.deepEqual(texts(address.footer), ['Örnek Cad. No: 5']);
    for (const pages of [[single], [first, second]]) {
        const { parsed } = await convertPdf(buildPdf(pages));
        assert.equal(texts(parsed.header).join(' '), 'Örnek Hukuk Bürosu Örnek Cad. No: 5');
        assert.equal(texts(parsed.elements).length, 1);
    }
});

test('the rest of a paragraph on a second page that begins further up than the first is no header', async () => {
    for (const rest of ['sözleşmenin tarafları arasında kurulan bu ilişki uyarınca tüm bedelin en geç ay sonunda ödenmesi gerekir.',
        'Örnek Şirketi, Örnek Limited Şirketi, Örnek Anonim Şirketi ve bunların kurduğu Örnek Ortaklığı arasında imzalanmıştır.', 'Örnek Ortaklığı arasında.']) {
        const [first, second] = [new PdfPage(), new PdfPage()];
        // (Ends in a full line, in the middle of its sentence)
        const words = prose('Başlangıç', 900).split(' ');
        run(first, words, 90, 760);
        run(second, prose('Devam', 100).split(' '), run(second, rest.split(' '), 42, 760) + 14, 760);
        const { parsed } = await convertPdf(buildPdf([first, second]));
        assert.equal(parsed.header, null, rest);
        assert.equal(texts(parsed.elements)[0], [...prose('Başlangıç', 900).split(' ').slice(0, -words.length), rest].join(' '));
    }
});

test('a last line at the foot of the second page, where the first ends a little earlier, is no footer', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    const words = prose('Başlangıç', 1500).split(' ');
    const set = { left: 85, right: 510 };
    run(first, words, 72, 740, set);
    const y = run(second, words, 76, 750, set);
    second.text(85, y + 14, 'Gereğini saygıyla arz ederim.');
    const { parsed } = await convertPdf(buildPdf([first, second]));
    assert.equal(parsed.footer, null);
    assert.equal(texts(parsed.elements).pop(), 'Gereğini saygıyla arz ederim.');
});

test('what stands outside the margins of a file\'s only page is its header and footer', async () => {
    const page = (header, footer) => {
        const own = new PdfPage();
        header(own);
        own.text(200, 90, 'SULH HUKUK MAHKEMESİNE', { font: 'B' });
        const y = run(own, prose('Başlangıç', 120).split(' '), 130, 700);
        own.text(400, y + 30, 'Av. Örnek Ad');
        footer(own);
        return convertPdf(buildPdf([own]));
    };
    const { parsed } = await page(own => own.text(72, 40, 'Dosya: 2024/15', { size: 9 }),
        own => own.line(72, 790, 523, 790).text(72, 803, 'Tel: 0(000) 111 22 33', { size: 9 }).text(517, 803, '1', { size: 9 }));
    assert.deepEqual(texts(parsed.header), ['Dosya: 2024/15']);
    assert.deepEqual(texts(parsed.footer).slice(1), ['Tel: 0(000) 111 22 33']);
    assert.ok(parsed.pageNumber);
    assert.deepEqual(texts(parsed.elements).slice(-1), ['Av. Örnek Ad']);
    assert.ok(!codes(parsed).includes('pdfVaryingHeaders'));
    // A name in bold may be a title; a note under the text isn't a footer, nor is a date at the text's own margin
    const { parsed: plain } = await page(own => own.text(230, 45, 'ÖRNEK HUKUK BÜROSU', { font: 'B' }),
        own => own.line(72, 770, 200, 770).text(72, 785, '1 Örnek Yazar, Örnek Eser, s. 5.', { size: 9 }));
    assert.equal(plain.header, null);
    assert.equal(plain.footer, null);
    const { parsed: dated } = await page(own => own.text(440, 60, '01.02.2024'), own => own.text(72, 760, 'Ekler: 3 adet'));
    assert.equal(dated.header, null);
    assert.equal(dated.footer, null);
});

test('a number that counts the pages leaves the text where footnotes come close to it', async () => {
    const pages = [1, 2].map(number => {
        const page = new PdfPage();
        run(page, prose(`Metin${number}`, 700).split(' '), 86, 690, { size: 10, leading: 18 });
        return page.line(72, 772, 216, 772).text(72, 785, `${number} Örnek Yazar, Örnek Eser, s. ${number + 4}.`, { size: 8 }).text(72, 806.2, String(number), { size: 10 });
    });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.ok(parsed.pageNumber);
    assert.ok(!texts(parsed.elements).some(text => /^\d$/.test(text)));
});

test('the line under a heading of one column is no blank after it, however little text follows', async () => {
    const draw = heading => {
        const page = new PdfPage();
        page.paragraph(80, `${prose('Soldaki', 60)} ${prose('Devam', 60)}`, { left: 72, right: 280, justify: true });
        page.paragraph(80, prose('Sağdaki', 50), { left: 315, right: 523, justify: true });
        // Level with a line of the left column, and with one line under it
        page.text(315, 296, heading, { font: 'B' }).line(315, 300, 523, 300);
        return convertPdf(buildPdf([page.text(315, 326, 'Bu süre bir yıldır.')]));
    };
    const { parsed } = await draw('Sözleşmenin Süresi');
    const own = texts(parsed.elements);
    assert.ok(own.includes('Sözleşmenin Süresi'), own.map(text => text.slice(0, 60)).join('\n'));
    assert.ok(!own.some(text => text.includes('_')) && codes(parsed).includes('pdfDrawings'));
});

test('the lines of a list item that hang under its text stay one, though they end as much earlier as they are set in', async () => {
    const page = new PdfPage();
    let y = run(page, prose('Başlangıç', 60).split(' '), 90, 760);
    // Words that take the width between two places as nearly as they can, with their ordinary spaces
    const fill = (start, width) => {
        const line = [start];
        while (widthOf([...line, 'sözleşmenin'].join(' '), 12) < width) line.push(WORDS[line.length % 9]);
        const last = WORDS.concat(WORDS.map(word => `${word}lar`)).sort((a, b) => Math.abs(widthOf([...line, a].join(' '), 12) - width) - Math.abs(widthOf([...line, b].join(' '), 12) - width))[0];
        return [...line, last].join(' ');
    };
    const items = [['a)', fill('Örnek', 394), fill('kargo', 381), 'dosyadadır.'], ['b)', fill('Karşı', 394), fill('ihtar', 381), 'açıktır.']];
    for (const [marker, ...own] of items) {
        page.text(92, y, `${marker} `);
        for (const text of own) page.text(107, (y += 16) - 16, text);
        y += 8;
    }
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(texts(parsed.elements).slice(1).map(text => text.replace(/[→ ]+/g, ' ')), items.map(item => item.join(' ')));
});

test('a page that is one table from its edge on doesn\'t keep the header of the others in the text', async () => {
    const header = page => page.text(72, 26, 'Av. Örnek Ad', { size: 9 }).text(440, 26, 'Hukuk Bürosu', { size: 9 });
    const pages = runningPages(3, header, { top: 72, length: 1500 });
    const last = header(new PdfPage());
    for (let y = 12; y <= 780; y += 24) last.line(60, y, 535, y);
    for (const x of [60, 300, 535]) last.line(x, 12, x, 780);
    for (let y = 52; y < 780; y += 24) last.text(66, y, `Kayıt ${y}`).text(306, y, `Tutar ${y * 3}`);
    const { parsed } = await convertPdf(buildPdf([...pages, last]));
    assert.deepEqual(texts(parsed.header), ['Av. Örnek Ad→Hukuk Bürosu']);
    assert.ok(texts(parsed.elements)[0].startsWith('Başlangıç'));
    assert.equal(texts(parsed.elements).filter(text => text.includes('Hukuk Bürosu')).length, 1);
});

test('a number between dashes at the top of both pages is the page\'s, though the text stands no further from it than its lines', async () => {
    const pages = [1, 2].map(number => {
        const page = new PdfPage().centered(33, `- ${number} -`);
        run(page, prose(`Metin${number}`, 500).split(' '), 53.5, 760, { leading: 25 });
        return page;
    });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.ok(parsed.pageNumber);
    assert.ok(!texts(parsed.elements).some(text => text.includes('- 1 -') || text.includes('- 2 -')));
});

test('a line over the whole width makes the text beyond it the footer of a file\'s only page', async () => {
    const page = new PdfPage();
    run(page, prose('Başlangıç', 120).split(' '), 90, 700);
    page.line(72, 790, 523, 790).text(72, 804, 'Örnek Hukuk Bürosu', { size: 12 });
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(texts(parsed.footer).slice(1), ['Örnek Hukuk Bürosu']);
    assert.equal(texts(parsed.elements).length, 1);
});

test('lines to sign on, alike on the pages of a form, stay over the names', async () => {
    const pages = [1, 2].map(i => {
        const page = new PdfPage();
        page.paragraph(90, prose(`Form${i}`, 90 + i * 30));
        return page.line(72, 700, 220, 700).text(72, 714, 'Kiracı').line(330, 700, 480, 700).text(330, 714, 'Kiraya veren');
    });
    const { content } = await convertPdf(buildPdf(pages));
    assert.ok((content.match(/_{10,}/g) || []).length >= 2);
});

test('a footer close under footnotes is a footer in a text with wide lines', async () => {
    const pages = [1, 2].map(i => {
        const page = new PdfPage();
        page.paragraph(90, prose(`Metin${i}`, 150), { leading: 22 });
        page.text(200, 90, String(i), { size: 7 });
        return page.line(72, 730, 216, 730).text(72, 744, `${i} Örnek kaynak, birinci bası, s. ${i}4.`, { size: 10 }).text(72, 756, `Aynı yer${i === 1 ? '' : 'de'}, s. 8${i}.`, { size: 10 })
            .centered(774, 'Örnek Şubesi - Tel: 000', { size: 10 }).right(523, 786, `Sayfa ${i}`, { size: 10 });
    });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.deepEqual(texts(parsed.footer), ['Örnek Şubesi - Tel: 000']);
    assert.ok(parsed.pageNumber);
    assert.ok(!texts(parsed.elements).some(text => /Şubesi|Sayfa/.test(text)));
});

test('a note under a page of tables in small type goes to the notes', async () => {
    const words = prose('Başlangıç', 420).split(' ');
    const pages = [0, 1].map(i => {
        const page = new PdfPage();
        const rows = Array.from({ length: i * 24 }, (_, k) => [`${k + 1}. kalem ${WORDS[k]} ${WORDS[(k * 7) % 26]}`, `${WORDS[(k * 5) % 26]} ve ${WORDS[(k * 3) % 26]} üzerine açıklama`]);
        if (i > 0) page.table([72, 260, 523], Array.from({ length: 25 }, (_, k) => 90 + k * 20), rows, { size: 10 });
        const y = run(page, words, i > 0 ? 600 : 90, i > 0 ? 640 : 690);
        page.text(72 + 300, y - 21, String(i + 1), { size: 7 });
        page.line(72, 706, 216, 706).text(72, 716, String(i + 1), { size: 6 }).text(77, 720, `Dipnot ${'AB'[i]} metni burada yer almaktadır.`, { size: 10 });
        return page;
    });
    pages.push(new PdfPage());
    run(pages[2], words, 90, 760);
    const { parsed } = await convertPdf(buildPdf(pages));
    const shown = texts(parsed.elements);
    assert.ok(!shown.some(text => /^_+$/.test(text)), shown.map(text => text.slice(0, 40)).join('|'));
    assert.deepEqual(shown.slice(-2).map(text => text.slice(0, 10)), ['1 Dipnot A', '2 Dipnot B']);
    assert.ok(examples(parsed, 'pdfFootnotes').length === 2);
});

test('the page number of a ruled header is found behind a colon and beside other numbers', async () => {
    const form = (revision, number) => [0, 1, 2].map(i => {
        const page = new PdfPage().table([72, 220, 400, 460, 523], [40, 60, 80], [['ÖRNEK KURUM', 'Örnek Form', 'Revizyon No', revision], ['Birim', 'Hukuk', 'Sayfa No', number(i + 1)]], { size: 9 });
        run(page, prose(`Metin${i}`, 460).split(' '), 110, 760);
        return page;
    });
    for (const [revision, number] of [[': 04', n => `: ${n} / 3`], [': 04', n => `: ${n}`], ['02', n => `${n} / 3`], ['02', n => String(n)]]) {
        const { parsed } = await convertPdf(buildPdf(form(revision, number)));
        assert.ok(codes(parsed).includes('pdfPageNumberWritten'), `${revision} ${number(1)}`);
        assert.ok(!texts(parsed.elements).some(text => /Revizyon|Sayfa/.test(text)));
        const header = texts(parsed.header).join(' ');
        assert.ok(header.includes(revision.replace(': ', '')) && !header.includes('3'), header);
    }
});

test('a number behind a colon that counts something else stays in its table', async () => {
    const pages = [1, 2, 3].map(i => {
        const page = new PdfPage().table([72, 200, 300], [40, 60, 80], [['Fatura No', `: ${i}`], ['Ek', `: ${i}`]], { size: 9 });
        page.paragraph(120, prose(`Metin${i}`));
        return page;
    });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.equal(parsed.header, null);
    for (const i of [1, 2, 3]) assert.ok(texts(parsed.elements).some(text => text.includes(`Fatura No | : ${i}`)));
});

test('a sign between a name and a number makes it the page\'s, a label for a number doesn\'t', async () => {
    const convert = async label => (await convertPdf(buildPdf(runningPages(3, (page, i) => page.right(523, 800, `${label}${i + 1}`, { size: 8 }))))).parsed;
    for (const word of ['belge', 'karar', 'Form']) {
        const parsed = await convert(`Örnek Hukuk | Örnek ${word} | `);
        assert.deepEqual(texts(parsed.footer), [`Örnek Hukuk | Örnek ${word}`]);
        assert.equal(texts(parsed.elements).length, 1);
        assert.ok(parsed.pageNumber);
    }
    for (const label of ['Örnek | Dosya No | ', 'Örnek Karar - ']) {
        const parsed = await convert(label);
        assert.equal(parsed.pageNumber, null, label);
        assert.equal(parsed.footer, null, label);
    }
});

test('page numbers named in capitals or by "numarası" are page numbers', async () => {
    for (const form of [n => `SAHİFE ${n} / 3`, n => `${n}. SAHİFE`, n => `SAHİFE NO: ${n}`, n => `Sayfa Numarası: ${n}`, n => `SAYFA NUMARASI ${n}`]) {
        const { parsed } = await convertPdf(buildPdf(runningPages(3, (page, i) => page.centered(800, form(i + 1), { size: 9 }))));
        assert.ok(parsed.pageNumber, form(1));
        assert.equal(texts(parsed.elements).length, 1, form(1));
    }
});

test('a letterhead that pushes the text down is a header, though it stands right against it', async () => {
    const lines = ['ÖRNEK HUKUK BÜROSU', 'Örnek Sok. No: 4', 'Tel: 000 000'];
    const heads = page => lines.forEach((line, i) => page.centered(46 + i * 14, line));
    // Its pages end with paragraphs, or in the middle of one
    const whole = await convertPdf(buildPdf([1, 2, 3].map(i => {
        const page = new PdfPage();
        heads(page);
        for (let k = 0, y = 88; k < (i === 3 ? 2 : 13); k++) y = page.paragraph(y, prose(`Paragraf${i}${k}`, 32), { leading: 14, justify: true }) + 6;
        return page;
    })));
    assert.equal(texts(whole.parsed.header).join(' '), lines.join(' '));
    assert.ok(!texts(whole.parsed.elements).some(text => /Örnek Sok/.test(text)));
    const cut = await convertPdf(buildPdf(runningPages(2, heads, { top: 88, bottom: 770, leading: 14, length: 800 })));
    assert.equal(texts(cut.parsed.header).join(' '), lines.join(' '));
    assert.equal(texts(cut.parsed.elements).length, 1);
});

test('the petitions of one client in a file, which begin alike, keep their beginnings', async () => {
    const pages = [1, 2, 3].map(i => {
        const page = new PdfPage().centered(60, 'ÖRNEK MAHKEMESİNE').text(72, 74, 'DAVACI : Ad Soyad');
        page.paragraph(88, `KONU : ${prose(`Dilekçe${i}`, 300)}`, { leading: 14 });
        return page.right(500, 700, 'Davacı Vekili').right(500, 714, 'Av. Ad Soyad');
    });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.equal(parsed.header, null);
    assert.equal(texts(parsed.elements).filter(text => /MAHKEMESİNE/.test(text)).length, 3);
});

test('a footer goes from a page whose text ends close to it, too', async () => {
    const lines = ['Örnek Hukuk Bürosu', 'Örnek Sok. No: 4', 'Tel: 000 000'];
    const pages = [768, 744, 744, 400].map((bottom, i) => {
        const page = new PdfPage();
        run(page, prose(`Metin${i}`, 900).split(' '), 88 + (bottom - 88) % 16, bottom);
        lines.forEach((line, k) => page.centered(784 + k * 14, line));
        return page;
    });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.equal(texts(parsed.footer).join(' '), lines.join(' '));
    assert.ok(!texts(parsed.elements).some(text => /Örnek Sok/.test(text)));
});

test('a page number in the margin beside the text doesn\'t cut the line level with it', async () => {
    // Between two lines, and a hair above the one that ends there
    for (const y of [420, 424.8]) for (const place of [() => 552, i => (i % 2 ? 36 : 552)]) {
        const { parsed } = await convertPdf(buildPdf(runningPages(4, (page, i) => {
            page.text(place(i), y, String(i + 1), { size: 9 }).line(place(i) - 4, y + 5, place(i) + 20, y + 5);
        }, { length: 1700 })));
        const [text, ...more] = texts(parsed.elements);
        assert.deepEqual(more, []);
        assert.ok(!/\d|_/.test(text));
        assert.ok(parsed.pageNumber);
        assert.ok(!codes(parsed).includes('pdfDrawings'));
    }
});

test('a page number close to the text goes with the short line Word sets at it', async () => {
    const pages = isLined => runningPages(4, (page, i) => {
        page.text(539, 420, String(i + 1), { size: 10 });
        if (isLined) page.line(537, 429, 559, 429);
    }, { length: 1700 });
    const { parsed } = await convertPdf(buildPdf(pages(true)));
    assert.equal(texts(parsed.elements).length, 1);
    assert.ok(parsed.pageNumber && !/\d|_/.test(texts(parsed.elements)[0]));
    assert.match((await convertPdf(buildPdf(pages(false)))).content, /\d/);
});

test('numbers in the margin that don\'t count the pages stay', async () => {
    const paragraphs = await convertPdf(buildPdf(runningPages(3, (page, i) => {
        for (const k of [0, 1, 2]) page.text(40, 154 + k * 160, String(i * 3 + k + 1), { size: 9 });
    })));
    for (let n = 1; n <= 9; n++) assert.ok(paragraphs.content.includes(String(n)));
    const single = await convertPdf(buildPdf(runningPages(1, page => page.text(552, 420, '1', { size: 9 }))));
    assert.ok(single.content.includes('1'));
});

test('a number of the text that goes up with the pages stays, in a cell, before an item or after a line', async () => {
    const items = ['Balkon demiri gevşemiştir', 'Mutfak dolabı şişmiştir', 'Tavan boyası dökülmüştür', 'Kapı eşiği çatlaktır'];
    const cases = {
        cell: (page, i) => page.text(76, 116, String(i + 1)).text(96, 116, items[i]).line(70, 102, 524, 102).line(70, 140, 524, 140)
            .line(70, 102, 70, 140).line(90, 102, 90, 140).line(524, 102, 524, 140),
        // Nothing is ruled between the number and the text
        row: (page, i) => page.text(40, 116, String(i + 1)).text(96, 116, items[i]).line(36, 102, 524, 102).line(36, 140, 524, 140),
        item: (page, i) => page.text(72, 116, String(i + 5)).text(90, 116, items[i]),
        far: (page, i) => page.text(36, 116, String(i + 1)).text(72, 116, items[i]),
        quantity: (page, i) => page.text(72, 116, items[i]).text(500, 116, String(i + 1))
    };
    for (const [name, draw] of Object.entries(cases)) {
        for (const hasFooter of [true, false]) {
            const { content, parsed } = await convertPdf(buildPdf(items.map((item, i) => {
                const page = new PdfPage().text(name === 'far' || name === 'quantity' ? 72 : 96, 84, `${'ABCD'[i]} bölümü`);
                draw(page, i);
                if (hasFooter) page.centered(800, `Sayfa ${i + 1} / 4`);
                return page.paragraph(170, prose(`Metin${i}`, 40), { left: 96 }) && page;
            })));
            items.forEach((item, i) => {
                const number = String(i + (name === 'item' ? 5 : 1));
                const text = content.replace(/\s+/g, '');
                assert.ok(text.includes((name === 'quantity' ? item + number : number + item).replace(/ /g, '')), `${name} ${hasFooter}: ${text.slice(0, 200)}`);
            });
            assert.equal(Boolean(parsed.pageNumber), hasFooter);
        }
    }
});

test('a number in the margin of a few pages, or beside a page number at the foot, stays', async () => {
    const some = await convertPdf(buildPdf(runningPages(5, (page, i) => (i === 2 || i === 3 ? page.text(552, 420, String(i + 1), { size: 9 }) : page))));
    for (const number of ['3', '4']) assert.ok(some.content.includes(number));
    const both = await convertPdf(buildPdf(runningPages(3, (page, i) => page.text(552, 420, String(i + 1), { size: 9 }).centered(810, `Sayfa ${i + 1} / 3`, { size: 9 }))));
    for (const number of ['1', '2', '3']) assert.ok(both.content.includes(number));
    assert.deepEqual(examples(both.parsed, 'pdfPageNumberWritten'), ['Sayfa 1 / 3']);
});

test('a number of all pages after plain spaces is the page\'s, one of a thing\'s parts isn\'t', async () => {
    const pages = own => runningPages(4, (page, i) => page.text(72, 800, own(i + 1), { size: 8 }));
    for (const [own, rest] of [[n => `Örnek Hukuk Bürosu ${n}/4`, 'Örnek Hukuk Bürosu'], [n => `Doğrulama kodu: 7K4Q-ZT19 (${n}/4)`, 'Doğrulama kodu: 7K4Q-ZT19'], [n => `${n}/4 Örnek Hukuk Bürosu`, 'Örnek Hukuk Bürosu']]) {
        const { parsed } = await convertPdf(buildPdf(pages(own)));
        assert.deepEqual(texts(parsed.footer), [rest]);
        assert.ok(parsed.pageNumber, rest);
    }
    // A page's number at the right of one word stays the page's
    const { parsed: named } = await convertPdf(buildPdf(runningPages(4, (page, i) => page.text(72, 800, 'Suret', { size: 8 }).right(523, 800, String(i + 1), { size: 8 }))));
    assert.deepEqual(texts(named.footer), ['Suret']);
    assert.ok(named.pageNumber);
    // Annexes and payments are counted so too, and so are the parts of a longer file
    for (const own of [n => `Örnek belge Ek ${n}/4`, n => `Ödeme planı Taksit ${n}/12`, n => `Nüsha ${n}/4`, n => `Birim ${n}/4`, n => `Örnek Hukuk Bürosu ${n % 2 + 1}/2`]) {
        const { parsed } = await convertPdf(buildPdf(pages(own)));
        assert.equal(parsed.pageNumber, null, own(1));
        assert.ok([...texts(parsed.elements), ...texts(parsed.footer)].includes(own(2)), own(2));
    }
});

test('the page and all pages far from a label are the page number, close to it they aren\'t', async () => {
    const at = x => runningPages(3, (page, i) => page.text(72, 800, 'Örnek Mah. Uzun Sok. No:', { size: 9 }).text(x, 800, `${i + 1} / 3`, { size: 9 }).text(72, 812, '12/19 Örnekkent', { size: 9 }));
    const far = (await convertPdf(buildPdf(at(490)))).parsed;
    assert.ok(far.pageNumber);
    assert.equal(texts(far.footer).join(' '), 'Örnek Mah. Uzun Sok. No: 12/19 Örnekkent');
    assert.equal((await convertPdf(buildPdf(at(196)))).parsed.pageNumber, null);
});

test('a number behind a name, or far from a label, on the same line of all pages is the page\'s', async () => {
    const convert = async (count, draw) => (await convertPdf(buildPdf(runningPages(count, draw, { length: count * 420 })))).parsed;
    const inBody = parsed => texts(parsed.elements).some(text => text !== '<break>' && !/sonu\.$/.test(text));
    for (const [count, own, rest] of [[2, n => `Örnek Hukuk - ${n}`], [3, n => `Örnek Rapor - ${n}`], [2, n => `Örnek Hukuk, s. ${n}`, 'Örnek Hukuk'], [2, n => `Örnek Hukuk Bürosu ${n}`],
        [3, n => `Ek-4 Keşif Raporu, p. ${n}`], [3, n => `Örnek Rapor (${n})`], [3, n => `${n} - Örnek Hukuk`, 'Örnek Hukuk'],
        [3, n => `Örnek Hizmet Sözleşmesi - ${n}`], [3, n => `Ek-3 Belge s. ${n}`, 'Ek-3 Belge'], [3, n => `2024/115 Esas - ${n}`, '2024/115 Esas']]) {
        for (const [size, y, edge] of [[9, 790, 'footer'], [12, 810, 'footer'], [10, 50, 'header']]) {
            const parsed = await convert(count, (page, i) => page.right(523, y, own(i + 1), { size }));
            assert.deepEqual(texts(parsed[edge]), [rest || own('').replace(/[\s,ps.()-]+$/, '')], own(1));
            assert.equal(parsed[edge][0].alignment, 'right');
            assert.ok(parsed.pageNumber && !inBody(parsed), own(1));
        }
    }
    // One of the title page, and a label at the other end of the line
    const later = await convert(4, (page, i) => i > 0 && page.centered(800, `Örnek Hukuk - ${i + 1}`, { size: 9 }));
    assert.ok(later.pageNumber && !inBody(later));
    assert.equal(later.footer[0].alignment, 'center');
    for (const [label, number] of [['Paraf:', n => String(n)], ['Paraf:', n => `s. ${n}`], ['İmza:', n => `pg. ${n}`], ['', n => `Sh: ${n}`], ['', n => `s. ${n}`]]) {
        const parsed = await convert(3, (page, i) => page.text(72, 800, label, { size: 9 }).right(523, 800, number(i + 1), { size: 9 }));
        assert.ok(parsed.pageNumber && !inBody(parsed), `${label} ${number(1)}`);
        assert.deepEqual(texts(parsed.footer), label ? [label] : []);
    }
});

test('a number behind the name of a thing of which each page has one stays with it', async () => {
    const cases = ['EK - ', 'Örnek belge Ek - ', 'Örnek Dosya No ', 'Duruşma - ', 'Fatura No: ', 'Örnek Tanık ', 'Örnek Sitesi Daire ', 'Örnek Kira Makbuzu ', 'Nüsha ', 'Birim ', 'Paraf: '].map(name => [n => `${name}${n}`]);
    // Far from its label, as on copies of a form, and beside a page number
    cases.push([String, 'Fatura No:'], [String, 'Sıra:'], [n => `Örnek Teklif - ${n}`, '', n => `Sayfa ${n} / 3`], [n => `Örnek Teklif - ${n * 2}`]);
    for (const [own, label = '', number = () => ''] of cases) {
        const { parsed } = await convertPdf(buildPdf(runningPages(3, (page, i) => page.text(72, 790, label, { size: 9 }).right(523, 790, own(i + 1), { size: 9 }).centered(40, number(i + 1), { size: 9 }))));
        const shown = [...texts(parsed.elements), ...texts(parsed.footer)];
        for (const n of [1, 2, 3]) assert.ok(shown.includes(`${label ? `${label}→` : ''}${own(n)}`), `${label} ${own(n)}: ${shown.map(text => text.slice(0, 40))}`);
    }
});

test('a numbered heading on top of pages that end early stays on each of them', async () => {
    for (const size of [12, 14]) {
        const pages = Array.from({ length: 3 }, (_, i) => {
            const page = new PdfPage().text(72, 55, `Örnek ek rapor ${i + 1}`, { size });
            run(page, prose(`Metin${i}`, 120).split(' '), 100, 760);
            return page;
        });
        const { parsed } = await convertPdf(buildPdf(pages));
        assert.equal(texts(parsed.header).length, 0);
        for (const n of [1, 2, 3]) assert.ok(texts(parsed.elements).includes(`Örnek ek rapor ${n}`));
    }
});

test('an article\'s heading after a clause left blank is a paragraph of its own', async () => {
    const page = new PdfPage().text(72, 100, `7.1.${'.'.repeat(70)}`);
    page.text(72, 118, 'Madde 8 - Örnek hükümler ve bunların uygulanması').text(72, 136, `8.1.${'.'.repeat(70)}`);
    const shown = texts((await convertPdf(buildPdf([page]))).parsed.elements);
    assert.equal(shown.length, 3, shown.join('|'));
    assert.ok(shown.includes('Madde 8 - Örnek hükümler ve bunların uygulanması'));
});

test('a page number on the line under a running title goes with it', async () => {
    for (const number of [n => `${n}/4`, n => String(n), n => `Sayfa ${n}`]) for (const hasFirst of [true, false]) {
        const { parsed } = await convertPdf(buildPdf(runningPages(4, (page, i) => (hasFirst || i > 0) &&
            page.text(72, 48, 'Örnek formun açıklamaları', { size: 11 }).right(523, 61, number(i + 1), { size: 11 }), { length: 1700 })));
        assert.deepEqual(texts(parsed.header), ['Örnek formun açıklamaları'], number(1));
        assert.ok(parsed.pageNumber && texts(parsed.elements).length === 1, number(1));
    }
});

test('a bold number alone at the top of several pages is the page\'s, a section\'s isn\'t', async () => {
    for (const [own, count] of [[n => `-${n}-`, 3], [n => String(n), 4], [n => `(${n})`, 3]]) {
        const { parsed } = await convertPdf(buildPdf(runningPages(count, (page, i) => i > 0 && page.centered(40, own(i + 1), { font: 'B' }))));
        assert.ok(parsed.pageNumber, own(2));
        assert.ok(!texts(parsed.elements).some(text => text === own(2)));
    }
    // Where the text begins, on a page or two only, or right over a heading on every page
    for (const [count, y, step = 16] of [[4, 75], [2, 40], [4, 58, 22]]) {
        const { parsed } = await convertPdf(buildPdf(runningPages(count, (page, i) => page.centered(y, String(i + 1), { font: 'B' }).centered(y + step, `Bölüm adı ${'abcd'[i]}`, { font: 'B' }), { top: 120 })));
        assert.ok(texts(parsed.elements).some(text => text.startsWith('2')), `${count} pages`);
    }
});

test('a framed stamp in the margin doesn\'t cut the sentence that runs over the page', async () => {
    const stamp = (page, top) => {
        page.table([370, 560], [top, top + 34], [], { size: 7 });
        page.text(376, top + 12, 'Dijital imzalayan: Örnek Kişi', { size: 7 }).text(376, top + 24, 'Tarih: 01.02.2024', { size: 7 });
    };
    for (const [stamped, top] of [[2, 20], [1, 786]]) {
        const { parsed } = await convertPdf(buildPdf(runningPages(3, (page, i) => i === stamped && stamp(page, top))));
        const all = texts(parsed.elements);
        assert.equal(all.filter(text => !text.startsWith('[')).length, 1, `at ${top}`);
        assert.equal(tablesIn(parsed).length, 1);
        assert.ok(rowsIn(tablesIn(parsed))[0].includes('Dijital imzalayan'));
    }
    // A small table with the text's data at the foot of the text stays where it stands
    const { parsed } = await convertPdf(buildPdf(runningPages(3, (page, i) => i === 1 && page.table([72, 300, 523], [745, 765], [['Tutar', '100,00']], { size: 9 }), { bottom: 730 })));
    const at = Array.from(parsed.elements).findIndex(({ type }) => type === 'table');
    assert.ok(at > 0 && at < parsed.elements.length - 1);
});

test('underlined, struck and highlighted text of a header or footer keeps its look, and leaves no note', async () => {
    const running = async draw => (await convertPdf(buildPdf(runningPages(3, draw, { top: 110 })))).parsed;
    const x1 = 72 + widthOf('Örnek Hukuk Bürosu', 10);
    const has = (runs, key) => runs.some(run => run[key] && /Hukuk/.test(run.text));
    for (const [y, edge] of [[40, 'header'], [800, 'footer']]) {
        const under = await running(page => page.text(72, y, 'Örnek Hukuk Bürosu', { size: 10 }).line(72, y + 1.5, x1, y + 1.5));
        assert.ok(has(under[edge][0].runs, 'underline'), edge);
        assert.ok(!codes(under).includes('pdfDrawings'));
        const struck = await running(page => page.text(72, y, 'Örnek Hukuk Bürosu', { size: 10 }).line(72, y - 2.8, x1, y - 2.8));
        assert.ok(has(struck[edge][0].runs, 'strike'), edge);
        const marked = await running(page => page.fill(72, y - 8, x1, y + 2.5, '1 1 0').text(72, y, 'Örnek Hukuk Bürosu', { size: 10 }));
        assert.ok(has(marked[edge][0].runs, 'background'), edge);
    }
    // The line across the page under a letterhead is one of its own
    const ruled = await running(page => page.text(72, 40, 'Örnek Hukuk Bürosu', { size: 10 }).line(72, 52, 523, 52));
    assert.ok(!has(ruled.header[0].runs, 'underline'));
    assert.match(texts(ruled.header)[1], /^_+$/);
    // Under texts at both ends of it, too
    const both = await running(page => page.text(72, 40, 'Örnek Hukuk Bürosu', { size: 10 }).right(523, 40, 'Dosya 2024/1', { size: 10 }).line(72, 43, 523, 43));
    assert.ok(!both.header[0].runs.some(run => run.underline));
    assert.ok(codes(both).includes('pdfDrawings'));
});

test('a heading at the top of a page takes what follows it there, a table and a picture too', async () => {
    const start = (y, name = 'Başlangıç') => {
        const page = new PdfPage();
        return page.text(72, run(page, prose(name, 600).split(' '), 90, y), 'Son sözü budur.');
    };
    const follow = [
        page => page.table([72, 300, 523], [110, 130, 150], [['Ad', 'Pay'], ['Bir', '1']]),
        page => page.picture(72, 110, 200, 210, { gray: (column, row) => (column * row) % 200 }),
        page => page.paragraph(120, prose('Sonraki', 60))
    ];
    for (const draw of follow) {
        const second = new PdfPage().text(72, 90, 'EK 1', { font: 'B' });
        draw(second);
        const { parsed } = await convertPdf(buildPdf([start(600), second]));
        assert.ok(texts(parsed.elements).some((text, i, all) => text === '<break>' && all[i + 1] === 'EK 1'), draw.toString());
    }
    const room = new PdfPage().text(72, 90, 'EK 1', { font: 'B' });
    room.paragraph(120, prose('Sonraki', 60));
    const { parsed } = await convertPdf(buildPdf([start(760), start(690, 'Devam'), room]));
    assert.ok(texts(parsed.elements).includes('<break>'), 'room for the heading, not for the text after it');
    const full = await convertPdf(buildPdf([start(755), room]));
    assert.ok(!texts(full.parsed.elements).includes('<break>'));
    // A heading of the running text only moved with its text where that didn't fit
    for (const [bottom, hasBreak] of [[690, false], [645, true]]) {
        const heading = new PdfPage().text(72, 90, 'DELİLLER', { font: 'B' });
        heading.paragraph(120, prose('Sonraki', 60));
        const moved = await convertPdf(buildPdf([start(760), start(bottom, 'Devam'), heading]));
        assert.equal(texts(moved.parsed.elements).includes('<break>'), hasBreak, String(bottom));
    }
});

test('the lines of a stamp in a header stay lines, a notice over several lines stays one paragraph', async () => {
    const headed = async lines => (await convertPdf(buildPdf(runningPages(3, page => lines.forEach((text, i) => page.text(384, 24 + i * 10, text, { size: 8 })))))).parsed;
    const stamp = ['Dijital imzalayan: Örnek Kişi Soyadı', 'Tarih: 01.02.2024 10:15', 'Sebep: Onay'];
    assert.deepEqual(texts((await headed(stamp)).header), stamp);
    const plain = ['Örnek Hukuk Bürosu ve Ortakları', 'Uzun Sokak 12 Örnekkent', 'Kat Üç'];
    assert.deepEqual(texts((await headed(plain)).header), plain);
    const notice = ['Bu belge güvenli elektronik imza ile', 'imzalanmıştır ve elektronik ortamda', 'saklanmaktadır.'];
    assert.deepEqual(texts((await headed(notice)).header), [notice.join(' ')]);
});

test('short labels further from their fields than the others are labels too', async () => {
    const fields = (gap, names) => {
        const page = new PdfPage().text(72, 60, 'BAŞVURU FORMU');
        names.forEach((name, i) => {
            const y = 100 + i * 28;
            page.text(72, y, name).table([200 + gap, 500], [y - 14, y + 6], [[`Değer ${i + 1}`]]);
        });
        return page.text(72, 330, 'Bilgilerin doğruluğunu beyan ederim.');
    };
    const names = ['Adı Soyadı:', 'T.C. Kimlik No:', 'Doğum Tarihi:', 'Adres:', 'E-posta:'];
    const { parsed } = await convertPdf(buildPdf([fields(0, names)]));
    assert.deepEqual(rowsIn(tablesIn(parsed)), names.map((name, i) => `${name} | Değer ${i + 1}`));
    // Further off than that, but alike in all rows of the form
    const wide = await convertPdf(buildPdf([fields(50, names)]));
    assert.deepEqual(rowsIn(tablesIn(wide.parsed)), names.map((name, i) => `${name} | Değer ${i + 1}`));
    // All of them far off: texts of their own
    const far = await convertPdf(buildPdf([fields(140, names)]));
    assert.ok(rowsIn(tablesIn(far.parsed)).every(row => !row.includes(':')));
});

test('a letterhead\'s picture missing from a page, or on every other page, is the header\'s', async () => {
    const draw = has => convertPdf(buildPdf([0, 1, 2, 3, 4, 5].map(i => {
        const page = new PdfPage();
        if (has(i)) page.image(72, 30, 152, 60);
        page.paragraph(100, prose(`Metin${i}`));
        return page;
    })));
    for (const has of [i => i < 5, i => i % 2 === 0, i => i % 2 === 1]) {
        const { parsed } = await draw(has);
        assert.deepEqual(texts(parsed.header), ['[image]']);
        assert.ok(!texts(parsed.elements).includes('[image]'));
        assert.ok(codes(parsed).includes('pdfVaryingHeaders'));
    }
    const { parsed } = await draw(i => i === 1 || i === 3);
    assert.equal(parsed.header, null);
});

// ---- Columns -------------------------------------------------------------------------------------

const [FIRST, SECOND] = [{ left: 72, right: 287, justify: true, size: 11, leading: 13 }, { left: 308, right: 523, justify: true, size: 11, leading: 13 }];

test('a column goes on below the end of the other, with its items, headings, tables and pictures', async () => {
    const page = new PdfPage();
    let y = page.paragraph(90, prose('Sol1', 90), FIRST);
    y = page.paragraph(y + 5, prose('Sağ1', 20).replace('Sağ1', 'Sol2'), FIRST);
    page.centered(y + 8, '');
    page.text(140, y + 8, 'ARA BAŞLIK', { size: 11 });
    y = page.paragraph(y + 26, prose('Sol3', 60), FIRST);
    page.text(90, y + 5, 'a) Birinci belge', { size: 11 }).text(90, y + 18, 'b) İkinci belge', { size: 11 });
    page.table([72, 180, 287], [y + 30, y + 48, y + 66], [['Kalem', 'Tutar'], ['Kira', '100 TL']], { size: 10 });
    page.image(120, y + 76, 220, y + 116);
    page.paragraph(y + 134, prose('Sol4', 60), FIRST);
    page.paragraph(90, prose('Sağ1', 80), SECOND);
    const { parsed } = await convertPdf(buildPdf([page]));
    const found = texts(parsed.elements).map(text => text.split(' ')[0]);
    assert.deepEqual(found, ['Sol1', 'Sol2', 'ARA', 'Sol3', 'a)', 'b)', '[Kalem', '[image]', 'Sol4', 'Sağ1']);
});

test('the last lines of a quotation set in within a column stay with it', async () => {
    const page = new PdfPage();
    let y = page.paragraph(90, prose('Sol1', 120), FIRST);
    y = page.paragraph(y + 5, prose('Alıntı', 45), { ...FIRST, left: 108, right: 252 });
    // (Drawn as programs do, the first column to its foot)
    page.paragraph(y + 5, prose('Sol2', 44), FIRST);
    page.paragraph(90, prose('Sağ1', 110), SECOND);
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(texts(parsed.elements).map(text => text.split(' ')[0]), ['Sol1', 'Alıntı', 'Sol2', 'Sağ1']);
    assert.ok(texts(parsed.elements).every(text => /sonu\.$/.test(text)));
});

test('a heading or signatures between or under columns end them', async () => {
    const block = (page, y, names) => Math.max(...names.map(([a, b], i) => {
        const set = i === 0 ? FIRST : SECOND;
        return page.paragraph(page.paragraph(y, prose(a, 60), set) + 5, prose(b, 60), set);
    }));
    const headed = new PdfPage();
    let y = block(headed, 90, [['Bir', 'İki'], ['Üç', 'Dört']]);
    headed.text(72, y + 20, 'BÖLÜM', { size: 13, font: 'B' });
    block(headed, y + 46, [['Beş', 'Altı'], ['Yedi', 'Sekiz']]);
    const signed = new PdfPage();
    y = block(signed, 90, [['Bir', 'İki'], ['Üç', 'Dört']]);
    signed.text(72, y + 24, 'Tarih: 01.02.2024');
    signed.text(130, y + 60, 'KİRAYA VEREN').text(380, y + 60, 'KİRACI').text(130, y + 78, 'Ad Soyad').text(380, y + 78, 'Başka Ad');
    const beginnings = async page => texts((await convertPdf(buildPdf([page]))).parsed.elements).map(text => text.split(' ')[0]);
    assert.deepEqual(await beginnings(headed), ['Bir', 'İki', 'Üç', 'Dört', 'BÖLÜM', 'Beş', 'Altı', 'Yedi', 'Sekiz']);
    const found = await beginnings(signed);
    assert.deepEqual(found.slice(0, 6), ['Bir', 'İki', 'Üç', 'Dört', 'Tarih:', 'KİRAYA']);
    assert.equal(found.length, 7);
});

test('a list of the page\'s whole width under the columns follows both, though its lines are short', async () => {
    const page = new PdfPage();
    const y = page.paragraph(90, prose('Sol1', 160), FIRST);
    page.paragraph(90, prose('Sağ1', 155), SECOND);
    page.text(72, y + 24, 'KAYNAKÇA', { size: 11, font: 'B' });
    page.text(72, y + 42, 'Ad Soyad, Örnek Hukuku, Örnekova 2001, s. 10.', { size: 11 });
    page.text(72, y + 60, 'Ad Soyad, Başka Örnekler, Örnekova 2005, s. 30-41.', { size: 11 });
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(texts(parsed.elements).map(text => text.split(' ')[0]), ['Sol1', 'Sağ1', 'KAYNAKÇA', 'Ad', 'Ad']);
});

// ---- Shaded cells --------------------------------------------------------------------------------

/**
 * A table whose first row is shaded as Word paints it: strips as wide as the cell's margins at both
 * sides, one below and one above where the text leaves room, and one for each line of text
 */
function shadedHeading(page, xs, y, titles, { color, margin = 5.4, lines, border, rows, text = '1 g' }) {
    const [size, step] = [10, 13.2];
    const end = y + lines * step;
    xs.slice(1).forEach((right, i) => {
        const [x0, x1] = [xs[i] + 0.5, right];
        const own = titles[i].split('/');
        const top = y + Math.floor((lines - own.length) / 2) * step;
        const bottom = top + own.length * step;
        if (top > y) page.fill(x0, y, x1, top, color);
        page.fill(x0, top, x0 + margin, bottom, color).fill(x1 - margin, top, x1, bottom, color);
        if (bottom < end) page.fill(x0, bottom, x1, end, color);
        own.forEach((title, k) => {
            page.fill(x0 + margin, top + k * step, x1 - margin, top + (k + 1) * step, color);
            page.text((x0 + x1 - widthOf(title, size)) / 2, top + k * step + 10, title, { size, color: text });
        });
    });
    const ys = [y, ...rows.map((row, r) => end + r * 14.5), end + rows.length * 14.5];
    rows.forEach((row, r) => row.forEach((cell, i) => page.text(xs[i] + 6, end + r * 14.5 + 11, cell, { size })));
    if (border) for (const at of ys) page.line(xs[0], at, xs[xs.length - 1], at);
    if (border) for (const at of xs) page.line(at, y, at, ys[ys.length - 1]);
    return ys[ys.length - 1];
}

test('cells Word shades in pieces are cells with a color: no bars, pictures or thick lines', async () => {
    const xs = [70, 219, 319, 419, 525];
    const rows = [['Personel', '1.250,00', '300,00', '1.550,00'], ['Bakım', '90,00', '10,00', '100,00']];
    const heads = [['Tür', 'Birim', 'Pay', 'Toplam'], ['Tür', 'Birim/toplamı', 'Genel/pay', 'Toplam'], ['Tür', 'Birim/toplamı', 'Genel/gider/payı', 'Toplam'],
        ['Tür', 'Birim/toplamı', 'Başka/yere/verilen/payların/yıllık/tutarı', 'Toplam']];
    const colors = [['0.27 0.45 0.77', '1 g'], ['0 g', '1 g'], ['0.85 g', '0 g']];
    for (const titles of heads) for (const [color, text] of colors) for (const margin of [3.4, 5.4]) for (const border of [true, false]) {
        const page = new PdfPage().text(70, 80, 'Örnek gider tablosu aşağıda gösterilmiştir.');
        const lines = Math.max(...titles.map(title => title.split('/').length));
        const end = shadedHeading(page, xs, 100, titles, { color: / g$/.test(color) ? Array(3).fill(color.split(' ')[0]).join(' ') : color, margin, lines, border, rows, text });
        page.text(70, end + 40, 'Yukarıdaki tablo kabul edilmiştir.');
        const { parsed, content } = await convertPdf(buildPdf([page]));
        const name = `${lines} lines, ${color}, ${margin}, ${border}`;
        const tables = Array.from(parsed.elements).filter(({ type }) => type === 'table');
        assert.equal(tables.length, 1, name);
        assert.deepEqual(texts(tables), [`[${[titles.map(title => title.replace(/\//g, ' / ')), ...rows].map(row => row.join(' | ')).join(' || ')}]`], name);
        assert.ok(Array.from(tables[0].rows[0].cells).every(({ bgColor }) => bgColor), name);
        assert.ok(!/█/.test(content) && !/<image/.test(content), name);
        assert.ok(!codes(parsed).some(code => ['pdfDrawings', 'pdfFigureText', 'pdfCoveredText'].includes(code)), name);
    }
});

test('names blacked out in and beside shaded cells stay blacked out', async () => {
    const page = new PdfPage().text(70, 80, 'Örnek liste aşağıdadır.');
    const xs = [70, 219, 319, 419, 525];
    const end = shadedHeading(page, xs, 100, ['Ad', 'Birim', 'Pay', 'Toplam'], { color: '0.85 0.85 0.85', lines: 1, border: true, rows: [['Gizli Kişi', '1', '2', '3']], text: '0 g' });
    page.fill(76, end - 13, 76 + widthOf('Gizli Kişi', 10), end - 1, '0 0 0');
    page.text(70, end + 40, 'Tanık').text(110, end + 40, 'Saklı Ad').text(170, end + 40, 'dinlendi.').fill(109, end + 30, 160, end + 43, '0 0 0');
    page.text(70, end + 54, 'Tanık').text(170, end + 54, 'gelmedi.').fill(109, end + 44, 160, end + 57, '0 0 0');
    const { parsed, content } = await convertPdf(buildPdf([page]));
    assert.ok(!/Gizli|Saklı/.test(content));
    assert.equal((content.match(/█+/g) || []).length, 3);
    assert.ok(codes(parsed).includes('pdfCoveredText'));
});

test('bars painted with an outline of their own color, with nothing left under them, are no tables', async () => {
    const bar = (page, x0, x1, y, color = '0 0 0') => page.raw(`${color} RG ${color} rg 1 w ${x0} ${page.height - y - 3.5} ${x1 - x0} 13.5 re B`);
    const drawn = label => {
        const page = new PdfPage().text(72, 80, 'Davacı').text(200, 80, 'duvarı yıkıldığını söylemiştir.');
        bar(page, 112, 190, 80);
        page.text(72, 98, 'Tanık').text(170, 98, 've').text(260, 98, 'bunu doğrulamıştır.');
        bar(page, 104, 164, 98);
        bar(page, 188, 254, 98);
        if (label) page.text(114, 79, 'SAN', { size: 6.5, color: '1 1 1' });
        page.paragraph(130, prose('Metin'));
        return page;
    };
    const { parsed, content } = await convertPdf(buildPdf([drawn(false)]));
    assert.equal(tablesIn(parsed).length, 0);
    assert.match(content, /Davacı █+ +duvarı yıkıldığını söylemiştir\.\s*Tanık █+ ve █+ bunu/);
    const labelled = await convertPdf(buildPdf([drawn(true)]));
    assert.equal(tablesIn(labelled.parsed).length, 0);
    assert.match(labelled.content, /Davacı\s+SAN█+ +duvarı/);
    // Dark cells with a heading stay a table's
    const xs = [72, 200, 330, 460];
    const page = new PdfPage().text(72, 60, 'Örnek liste');
    [0, 1, 2].forEach(i => {
        page.raw(`0 0 0 RG 0 0 0 rg 1 w ${xs[i]} ${page.height - 120} 128 20 re B`);
        if (i < 2) page.text(xs[i] + 4, 114, ['Ad', 'Pay'][i], { color: '1 1 1' });
    });
    page.table(xs, [120, 140, 160], [['Bir', '1', 'a'], ['İki', '2', 'b']]);
    const table = await convertPdf(buildPdf([page]));
    assert.deepEqual(rowsIn(tablesIn(table.parsed)), ['Ad | Pay | ', 'Bir | 1 | a', 'İki | 2 | b']);
    assert.ok(!table.content.includes('█'));
});

test('a bar right under another with a label on it still blacks out its words', async () => {
    const page = new PdfPage();
    for (const [i, y] of [100, 116, 132].entries()) {
        page.text(72, y, `Satır ${i + 1}`).fill(112, y - 11.5, 190, y + 4.5, '0 0 0').text(196, y, 'devam metni');
    }
    page.text(120, 100, 'GİZLİ', { color: '1 1 1' });
    page.paragraph(170, prose('Metin'));
    const { content } = await convertPdf(buildPdf([page]));
    assert.match(content, /Satır 2 █+\s+devam/);
    assert.match(content, /Satır 3 █+\s+devam/);
});

// ---- Tables over pages, forms --------------------------------------------------------------------

/** Tables of rows of cells, one on each page, down to its foot */
const tablePages = (sheets, xs = [72, 260, 523], height = 18) => sheets.map(rows => {
    const page = new PdfPage();
    const top = 780 - rows.length * height;
    return page.table(xs, Array.from({ length: rows.length + 1 }, (_, i) => top + i * height), rows, { size: 11 });
});
const tablesIn = parsed => Array.from(parsed.elements).filter(({ type }) => type === 'table');
const rowsIn = tables => tables.flatMap(table => Array.from(table.rows, row => Array.from(row.cells, cell => Array.from(cell.paragraphs, textOf).join(' / ')).join(' | ')));

test('a first row that is the same on two pages is left out only if something shows it is a heading', async () => {
    const states = ['Geldi', 'Gelmedi', 'Özürlü'];
    const names = ['Tanık', 'Bilirkişi', 'Davacı', 'Davalı', 'Vekil'];
    const data = (k, count = 38) => Array.from({ length: count }, (_, i) => [names[(i * 3 + k) % 5], states[(i + k) % 3]]);
    const count = async (first, sheets) => {
        const { parsed } = await convertPdf(buildPdf(tablePages(sheets)));
        const rows = rowsIn(tablesIn(parsed));
        assert.equal(rows.length - rows.filter(row => row === first).length, sheets.flat().filter(row => row.join(' | ') !== first).length);
        return rows.filter(row => row === first).length;
    };
    // The values stand further down too
    const same = [data(0), data(1)].map(rows => [['Tanık', 'Gelmedi'], ...rows.filter(row => row.join() !== 'Tanık,Gelmedi')]);
    assert.equal(await count('Tanık | Gelmedi', same), 2);
    // Nothing tells the heading: twice is the safer error. On a third page it is one.
    const plain = [0, 1, 2].map(k => [['Sıfatı', 'Durumu'], ...data(k)]);
    assert.equal(await count('Sıfatı | Durumu', plain.slice(0, 2)), 2);
    assert.equal(await count('Sıfatı | Durumu', plain), 1);
    // Over numbers
    const numbers = [0, 1].map(k => [['Kalem', 'Tutar'], ...data(k).map(([name], i) => [name, `${i + 1}.${k}00,00`])]);
    assert.equal(await count('Kalem | Tutar', numbers), 1);
});

test('justified text beside justified text in the cells of a row stays whole, however wide its spaces', async () => {
    const LONG = 'kararların bugüne toplantısına yapılmadığından tebliğ açıktır düzenlediği uygulanmış yok alınan önceki ve bir bu tutanağı süre'.split(' ');
    for (const seed of [7, 13, 18, 119]) {
        const [left, right] = [[seed, 22], [seed + 2, 40]].map(([own, length]) => Array.from({ length }, (_, i) => LONG[(own * 7919 + i * i * 31 + i * (own + 3)) % 101 % LONG.length]));
        const page = new PdfPage().table([72, 297, 523], [100, 120, 420, 440], [['Taraf', 'Beyan'], ['', ''], ['Sonuç', 'Kabul']]);
        run(page, [...left], 136, 412, { left: 78, right: 291, leading: 13, size: 11 });
        run(page, [...right], 136, 412, { left: 303, right: 517, leading: 13, size: 11 });
        const { parsed } = await convertPdf(buildPdf([page]));
        const [table] = parsed.elements;
        assert.equal(table.rows.length, 3, `${seed}`);
        assert.deepEqual(Array.from(table.rows[1].cells, cell => Array.from(cell.paragraphs, textOf).join(' ').replace(/→/g, ' ')), [left.join(' '), right.join(' ')]);
    }
});

test('copies of a form on two pages stay two tables', async () => {
    const labels = Array.from({ length: 30 }, (_, i) => `Alan ${WORDS[i % WORDS.length]} ${'abcdefghijklmnopqrstuvwxyzçğışöü'[i]}`);
    const sheets = [0, 1].map(k => [['Mahkemesi', 'Örnek Mahkeme'], ...labels.map((label, i) => [label, `Yanıt ${k} ${i}`])]);
    const { parsed } = await convertPdf(buildPdf(tablePages(sheets)));
    assert.deepEqual(tablesIn(parsed).map(({ rows }) => rows.length), [31, 31]);
});

test('large boxes to tick in a table are check boxes, not columns', async () => {
    const mark = { 0: '☐', 1: '☒' };
    for (const [width, height] of [[22, 17], [24, 18], [23.25, 18]]) {
        const page = new PdfPage().text(72, 80, 'Başvuru sahibinin ilişkisi:');
        page.table([72, 230, 370, 523], [100, 150, 200], [['', '', ''], ['', '', '']]);
        const labels = [['Çalışan', 'Müşteri', 'Ziyaretçi'], ['Aday', 'Ortak', 'Vatandaş']];
        labels.forEach((row, r) => row.forEach((label, i) => {
            const [x, y] = [[72, 230, 370][i] + 5, 108 + r * 50];
            page.raw(`0 0 0 RG 1 w ${x} ${page.height - y - height} ${width} ${height} re S`);
            if (r === 0 && i === 1) page.raw(`0 0 0 RG 1 w ${x + 5} ${page.height - y - 4} m ${x + width - 5} ${page.height - y - height + 4} l S ${x + 5} ${page.height - y - height + 4} m ${x + width - 5} ${page.height - y - 4} l S`);
            page.text(x + width + 5, y + 12, label, { size: 10 });
        }));
        const { parsed } = await convertPdf(buildPdf([page]));
        const [table, ...more] = tablesIn(parsed);
        assert.equal(more.length, 0);
        assert.deepEqual(rowsIn([table]).map(row => row.replace(/\s+/g, ' ').replace(/→/g, ' ')), labels.map((row, r) => row.map((label, i) => `${mark[r === 0 && i === 1 ? 1 : 0]} ${label}`).join(' | ')));
    }
});

test('small cells before labels stay cells', async () => {
    const page = new PdfPage().text(72, 80, 'Örnek liste');
    page.table([72, 96, 300, 523], [100, 118, 136, 154], [['', 'Birinci', 'Var'], ['', 'İkinci', 'Yok'], ['', 'Üçüncü', 'Var']], { size: 11 });
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(rowsIn(tablesIn(parsed)), [' | Birinci | Var', ' | İkinci | Yok', ' | Üçüncü | Var']);
});

test('a bullet painted in one step with a table\'s lines leaves them', async () => {
    const page = new PdfPage();
    const y = at => page.height - at;
    const rule = (x0, y0, x1, y1) => `${x0} ${y(y1)} ${x1 - x0} ${y1 - y0} re`;
    page.raw(`0 g ${rule(76, 93, 80, 97)} ${[140, 160, 180].map(at => rule(72, at, 400, at + 0.75)).join(' ')} ${[72, 200, 400].map(at => rule(at, 140, at + 0.75, 180.75)).join(' ')} f`);
    page.text(90, 100, 'Tek madde').text(77, 154, 'Kalem').text(205, 154, 'Tutar').text(77, 174, 'Aidat').text(205, 174, '450,00');
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.match(texts(parsed.elements)[0], /^▪→Tek madde$/);
    assert.deepEqual(rowsIn(tablesIn(parsed)), ['Kalem | Tutar', 'Aidat | 450,00']);
});

test('a table with lines only across parts the columns of a cell that fills its own', async () => {
    const rows = [['Gün', 'Harcama', 'Sorumlu', 'Bedel'], ['04.09.2023', 'Belgelerin çevrilmesi için yapılan toplam harcama', 'Kâtip', '3.410,00'], ['09.09.2023', 'Fotokopi', 'Vekil', '185,50'],
        ['21.09.2023', 'Haciz yerine gidiş geliş ile taşıma', 'Asıl', '6.075,00'], ['02.10.2023', 'İlan', 'Vekil', '990,00']];
    for (const size of [10, 11, 12, 14]) for (const gap of [10.5, 10.8, 12]) for (const from of [0, 1]) {
        const widths = rows[0].map((_, i) => Math.max(...rows.map(row => widthOf(row[i], size))));
        const xs = widths.reduce((all, width) => [...all, all[all.length - 1] + width + gap], [60]);
        const page = new PdfPage().text(60, 80, 'Harcamalar aşağıdadır.');
        rows.forEach((row, r) => row.forEach((cell, i) => page.text(xs[i], 114 + r * size * 1.8, cell, { size })));
        // With `from` 1 no line is drawn over the heading
        for (let r = from; r <= rows.length; r++) page.line(55, 114 - size * 1.3 + r * size * 1.8, xs[4], 114 - size * 1.3 + r * size * 1.8);
        const { parsed } = await convertPdf(buildPdf([page]));
        assert.deepEqual(rowsIn(tablesIn(parsed)), rows.map(row => row.join(' | ')), `${size} ${gap} ${from}`);
    }
});

test('an address at the foot of a page that ends early leaves it one page', async () => {
    // How high what is written on each page is, by the lines' own heights
    const { parsed } = await convertPdf(buildPdf([1, 2, 3].map(i => {
        const page = new PdfPage();
        run(page, prose(`Metin${i}`, 900).split(' '), 90, i === 2 ? 330 : 754, { leading: 16 });
        if (i === 2) page.centered(800, 'Örnek Sok. No: 4 Tel: 000 000', { size: 10 });
        return page;
    })));
    const foot = Array.from(parsed.elements).find(element => element.runs && /^Örnek Sok/.test(textOf(element)));
    const room = 841.89 - parsed.pageSetup.topMargin - parsed.pageSetup.bottomMargin;
    const above = 330 + 4 - 90 + 12;
    assert.ok(foot.spaceBefore > 100);
    assert.ok(above + foot.spaceBefore + 11.5 <= room, `${above} + ${foot.spaceBefore} in ${room}`);
});

/** A ruled table of cells with the text of each at the place the function gives, rows 20 pt apart */
function ruledTable(xs, rows, place, { size = 12, y = 100 } = {}) {
    const page = new PdfPage();
    for (let r = 0; r <= rows.length; r++) page.line(xs[0], y + r * 20, xs[xs.length - 1], y + r * 20);
    for (const x of xs) page.line(x, y, x, y + rows.length * 20);
    rows.forEach((row, r) => row.forEach((cell, i) => page.text(place(i, widthOf(cell, size), xs), y + 14 + r * 20, cell, { size })));
    return page;
}

/** The alignments of each column of the first table, from the top down */
const alignmentsIn = parsed => {
    const [table] = tablesIn(parsed);
    return Array.from(table.rows[0].cells, (_, i) => table.rows.map(row => row.cells[i].paragraphs[0].alignment || 'left').join(' '));
};

test('numbers in the middle of a narrow column are centered', async () => {
    const rows = [['1', 'Dilekçe'], ['2', 'Vekaletname örneği'], ['3', 'Tanık listesi'], ['4', 'Makbuz']];
    const { parsed } = await convertPdf(buildPdf([ruledTable([71, 106, 400], rows, (i, width, xs) => (i === 0 ? (xs[0] + xs[1] - width) / 2 : xs[i] + 5.4))]));
    assert.deepEqual(alignmentsIn(parsed), ['center center center center', 'left left left left']);
});

test('amounts all as wide that end at the margin of their cells are right-aligned, dates are not', async () => {
    const rows = [['48.769,36 TL', '01.02.2024'], ['31.418,76 TL', '04.05.2024'], ['25.598,72 TL', '07.08.2024']];
    const { parsed } = await convertPdf(buildPdf([ruledTable([71, 160, 230], rows, (i, width, xs) => xs[i + 1] - 5.4 - width)]));
    assert.deepEqual(alignmentsIn(parsed), ['right right right', 'left left left']);
});

/** The rows of all tables in order, each as its number of paragraphs and which of its top and bottom lines it has */
const boxRows = parsed => tablesIn(parsed).flatMap(table => Array.from(table.rows, ({ cells: [cell] }) =>
    `${cell.paragraphs.length}${cell.borders.top ? ' top' : ''}${cell.borders.bottom ? ' bottom' : ''}`));

/** A page with paragraphs of its own in a box, whose lines at the top and the foot can be left out */
function boxedPage(names, count, { top = true, bottom = true, y = 90, foot = null } = {}) {
    const page = new PdfPage();
    for (const name of names) y = run(page, prose(name, count).split(' '), y, 2000, { left: 80, right: 515 }) + 8;
    const end = foot || y;
    if (top) page.line(72, 74, 523, 74);
    if (bottom) page.line(72, end, 523, end);
    for (const x of [72, 523]) page.line(x, top ? 74 : 40, x, bottom ? end : 800);
    return page;
}

test('a box around more text than half a page has a row for each paragraph, a short one stays one row', async () => {
    const convertPages = async pages => (await convertPdf(buildPdf(pages))).parsed;
    const long = await convertPages([boxedPage(['Bir', 'İki', 'Üç', 'Dört'], 110)]);
    assert.deepEqual(boxRows(long), ['1 top', '1', '1', '1 bottom']);
    assert.deepEqual(rowsIn(tablesIn(long)).map(text => text.split(' ')[0]), ['Bir', 'İki', 'Üç', 'Dört']);
    assert.deepEqual(boxRows(await convertPages([boxedPage(['Bir', 'İki'], 30)])), ['2 top bottom']);
});

test('a box over three pages, with only its sides on the middle one, is one box', async () => {
    const { parsed } = await convertPdf(buildPdf([boxedPage(['Bir', 'İki', 'Üç', 'Dört'], 118, { bottom: false }),
        boxedPage(['Beş', 'Altı', 'Yedi', 'Sekiz'], 118, { top: false, bottom: false }), boxedPage(['Dokuz', 'On'], 60, { top: false })]));
    assert.equal(tablesIn(parsed).length, 1);
    assert.deepEqual(boxRows(parsed), ['1 top', ...Array(7).fill('1'), '2 bottom']);
    assert.deepEqual(rowsIn(tablesIn(parsed)).map(text => text.split(' ')[0]), ['Bir', 'İki', 'Üç', 'Dört', 'Beş', 'Altı', 'Yedi', 'Sekiz', 'Dokuz']);
});

test('a paragraph too long for a row is written without its box, in its place, and noted', async () => {
    const { parsed } = await convertPdf(buildPdf([boxedPage(['Bir'], 50), boxedPage(['İki'], 330), boxedPage(['Üç'], 50)]));
    const order = texts(parsed.elements).filter(text => text !== '<break>');
    assert.deepEqual(order.map(text => text.split(' ')[0]), ['[Bir', 'İki', '[Üç']);
    assert.ok(codes(parsed).includes('pdfDrawings'));
});

test('a number at the top of a page is not the rest of a heading merged down at the foot of the page before', async () => {
    const xs = [72, 108, 300, 523];
    const page = new PdfPage();
    run(page, prose('Metin', 560).split(' '), 90, 700);
    const centered = (sheet, i, y, text, to = i + 1) => sheet.text((xs[i] + xs[to] - widthOf(text, 10)) / 2, y, text, { size: 10 });
    for (const [y, from] of [[720, 72], [740, 108], [760, 72]]) page.line(from, y, 523, y);
    for (const x of xs) page.line(x, x === 300 ? 740 : 720, x, 760);
    centered(page, 0, 744, 'Gün');
    centered(page, 1, 734, 'Tutar', 3);
    centered(page, 1, 754, 'Talep');
    centered(page, 2, 754, 'Kabul');
    const next = new PdfPage();
    for (const y of [74, 94, 114]) next.line(72, y, 523, y);
    for (const x of xs) next.line(x, 74, x, 114);
    [['13', '100,00', '90,00'], ['14', '200,00', '80,00']].forEach((row, r) => row.forEach((text, i) => centered(next, i, 88 + r * 20, text)));
    const { parsed } = await convertPdf(buildPdf([page, next]));
    assert.deepEqual(rowsIn(tablesIn(parsed)), ['Gün | Tutar', ' | Talep | Kabul', '13 | 100,00 | 90,00', '14 | 200,00 | 80,00']);
});

test('columns ruled only across are told apart by where their lines start', async () => {
    // The key and the number stand in the middle of their rows, level with no line of the text
    const page = new PdfPage().text(72, 70, 'Aşağıdaki liste ektedir.');
    const xs = [72, 112, 430];
    const rules = [90, 110, 158, 206, 254];
    for (const y of rules) page.line(72, y, 523, y);
    ['Kalem', 'Açıklama', 'Tutar'].forEach((title, i) => page.text(xs[i] + 2, 104, title, { font: 'B' }));
    [1, 2, 3].forEach(i => {
        page.text(74, rules[i] + 28, `K${i}`).text(432, rules[i] + 28, `${i}.250,00`);
        page.text(114, rules[i] + 20, `Açık${i} dava sözleşme taraf ödeme fesih ihtar belge tanık`).text(114, rules[i] + 36, 'rapor karar kayıt.');
    });
    const { parsed } = await convertPdf(buildPdf([page]));
    const rows = rowsIn(tablesIn(parsed));
    assert.equal(rows[0], 'Kalem | Açıklama | Tutar');
    assert.deepEqual(rows.slice(1), [1, 2, 3].map(i => `K${i} | Açık${i} dava sözleşme taraf ödeme fesih ihtar belge tanık rapor karar kayıt. | ${i}.250,00`));
});

test('a table ruled only across, with a little room between its columns, is found under a header\'s rule as wide', async () => {
    const page = new PdfPage().text(72, 50, 'Örnek Hukuk Bürosu', { size: 9 }).line(72, 56, 523, 56);
    page.text(72, 90, '7.1.').paragraph(90, prose('Birinci', 40), { left: 100 });
    page.text(72, 150, '7.2.').paragraph(150, prose('İkinci', 40), { left: 100 });
    const rules = [230, 250, 334];
    for (const y of rules) page.line(72, y, 523, y);
    const xs = [77, 150, 390];
    const rows = [['01.02.2024', 'Tanık listesi verildi ve dosyaya kondu.', 'B-1'], ['12.12.2024', 'Bilirkişi raporu geldi.', 'B-22'],
        ['03.02.2025', 'Rapora itiraz edildi.', 'B-3'], ['04.05.2025', 'Keşif yapıldı.', 'B-4']];
    ['Tarih', 'İşlem', 'Belge'].forEach((title, i) => page.text(xs[i], 244, title, { font: 'B' }));
    rows.forEach((row, r) => row.forEach((cell, i) => page.text(xs[i], 266 + r * 20, cell)));
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(rowsIn(tablesIn(parsed)), [['Tarih', 'İşlem', 'Belge'], ...rows].map(row => row.join(' | ')));
    assert.ok(texts(parsed.elements).some(text => /^7\.2\.→?\s*İkinci/.test(text)));
});

test('text in a box with wide margins isn\'t centered', async () => {
    const page = new PdfPage();
    const y = page.paragraph(110, prose('Kutu', 50), { left: 86, right: 509 });
    for (const [x0, y0, x1, y1] of [[72, 90, 523, 90], [72, y, 523, y], [72, 90, 72, y], [523, 90, 523, y]]) page.line(x0, y0, x1, y1);
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.notEqual(tablesIn(parsed)[0].rows[0].cells[0].paragraphs[0].alignment, 'center');
});

test('a frame close under the top of a larger one is a box in it, and the text below stays whole', async () => {
    const frame = (page, [x0, y0, x1, y1]) => page.line(x0, y0, x1, y0).line(x0, y1, x1, y1).line(x0, y0, x0, y1).line(x1, y0, x1, y1);
    for (const gap of [0, 1, 2, 3, 6]) {
        const page = frame(frame(new PdfPage(), [66, 80, 530, 400]), [130, 80 + gap, 466, 140]);
        page.text(140, 100, 'Kutunun ilk satırı').text(140, 116, 'Kutunun ikinci satırı');
        page.paragraph(164, prose('Birinci', 60), { leading: 14 });
        page.paragraph(264, prose('İkinci', 60), { leading: 14 });
        const { parsed } = await convertPdf(buildPdf([page]));
        const [table, ...more] = tablesIn(parsed);
        assert.deepEqual(more, []);
        const paragraphs = Array.from(table.rows, ({ cells }) => Array.from(cells, cell => Array.from(cell.blocks || cell.paragraphs))).flat(2);
        const inside = paragraphs.find(({ type }) => type === 'table');
        if (gap > 0) assert.match(rowsIn([inside]).join(), /ilk satırı.*ikinci satırı/, `${gap} pt`);
        for (const name of ['Birinci', 'İkinci']) assert.ok(paragraphs.some(paragraph => paragraph.runs && textOf(paragraph) === prose(name, 60)), `${gap} pt, ${name}`);
    }
});

test('rows of numbers, dates or names in capitals are read across, text in capitals down its columns', async () => {
    const names = ['ADA DENEME', 'BESTE ÖRNEK KAYA', 'CEM DENEME USTA', 'DURU SU ÖRNEK', 'EGE CAN DENEME', 'GAYE NUR ÖRNEK'];
    const lists = {
        names: names.map((name, i) => [name, `${['ÇINAR', 'PAPATYA', 'IHLAMUR'][i % 3]} ${i % 2 ? 'CADDESİ' : 'SOKAK'} ÖRNEKŞEHİR`]),
        dates: names.map((_, i) => [`01.01.${2015 + i} - 31.12.${2015 + i}`, `365   17${i},45   ${i + 1}.250,00`]),
        accounts: names.map((_, i) => [`TR00 0000 0000 0000 0000 001${i}`, `${i + 1}.250,00 TL ve ${i}`])
    };
    for (const [name, rows] of Object.entries(lists)) {
        for (const second of [220, 300]) {
            const page = new PdfPage().text(72, 90, 'Aşağıdaki çizelge esas alınmıştır.');
            rows.forEach(([a, b], i) => page.text(76, 120 + i * 18, a, { size: 10 }).text(second, 120 + i * 18, b, { size: 10 }));
            const { parsed } = await convertPdf(buildPdf([page]));
            const shown = texts(parsed.elements).join('|').replace(/[ →]+/g, ' ');
            for (const [a, b] of rows) assert.ok(shown.includes(`${a} ${b.replace(/ +/g, ' ')}`), `${name} ${second}: ${shown}`);
        }
    }
    const page = new PdfPage();
    const [left, right] = ['Birinci', 'İkinci'].map(name => prose(name, 70).toLocaleUpperCase('tr'));
    page.paragraph(100, left, { left: 72, right: 285, size: 9, leading: 14 });
    page.paragraph(100, right, { left: 310, right: 523, size: 9, leading: 14 });
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(texts(parsed.elements), [left, right]);
});

test('numbers in the middle of their cells are centered under a heading at the left', async () => {
    // The heading ends where the numbers happen to end
    const [x0, heading] = [300, 'Haftalık'];
    const center = x0 + 5 + widthOf(heading, 10) - widthOf('43', 10) / 2;
    const page = new PdfPage().table([72, x0, 2 * center - x0], [100, 116, 132, 148, 164, 180], [['Kalem', heading], ['A dönemi'], ['B dönemi'], ['C dönemi'], ['D dönemi']], { size: 10 });
    ['43', '44', '45', '46'].forEach((own, i) => page.text(center - widthOf(own, 10) / 2, 128 + i * 16, own, { size: 10 }));
    const [table] = tablesIn((await convertPdf(buildPdf([page]))).parsed);
    assert.deepEqual(Array.from(table.rows, row => row.cells[1].paragraphs[0].alignment), ['left', 'center', 'center', 'center', 'center']);
});

test('the texts of a table without lines stay in their cells, however they wrap', async () => {
    const draw = (rows, { isCentered = false, isJustified = false } = {}) => {
        const page = new PdfPage().text(72, 80, 'İşlemler aşağıda sıralanmıştır.');
        let y = 110;
        for (const cells of rows) {
            const height = Math.max(...cells.map(cell => cell.length));
            cells.forEach((cell, i) => cell.forEach((text, k) => page.text([76, 152, 385][i], y + (k + (isCentered ? (height - cell.length) / 2 : 0)) * 14, text,
                { wordSpacing: isJustified && i === 1 && k < cell.length - 1 ? (371 - 152 - widthOf(text, 12)) / (text.split(' ').length - 1) : 0 })));
            y += height * 14 + 6;
        }
        return page.text(72, y + 16, 'Takdir mahkemenindir.');
    };
    const one = [[['Tarih'], ['İşlem'], ['Açıklayan']],
        [['04.03.2025'], ['Yerinde tapu kayıtları ile sınırların', 'karşılaştırılması ve krokinin çizilmesi'], ['Fen memuru Ad']],
        [['11.03.2025'], ['Rapor'], ['Selin Ak']], [['19.03.2025'], ['Raporun taraflara tebliği ile sürenin', 'işlemeye başlaması'], ['Yazı işleri']]];
    // The rest of a description isn't the rest of the last text on its line, and goes on in its cell
    const { parsed: single } = await convertPdf(buildPdf([draw(one)]));
    assert.deepEqual(rowsIn(tablesIn(single)), one.map(row => row.map(cell => cell.join(' ')).join(' | ')));
    // Where more than one text wraps, or all are centered, the lines are cells
    const two = one.map(row => [...row]);
    two[1][2] = ['Fen memuru', 'Ad Soyad'];
    two[3][1] = ['Raporun taraflara tebliği ile sürenin', 'işlemeye başlaması ve buna bağlı olarak', 'düzenlenen tutanak'];
    for (const isCentered of [false, true]) {
        const { parsed } = await convertPdf(buildPdf([draw(two, { isCentered })]));
        assert.deepEqual(rowsIn(tablesIn(parsed)), two.map(row => row.map(cell => cell.join(' ')).join(' | ')), String(isCentered));
        assert.deepEqual(texts(parsed.elements).filter(text => !text.startsWith('[')), ['İşlemler aşağıda sıralanmıştır.', 'Takdir mahkemenindir.']);
    }
    // The first row can be the one whose texts stand over its date, and a justified cell's words far apart
    const middle = [two[1], two[3], two[2], [['25.03.2025'], ['Karar'], ['Selin Ak']], [['26.03.2025'], ['Tebliğ'], ['Can Er']]];
    const { parsed: tall } = await convertPdf(buildPdf([draw(middle, { isCentered: true })]));
    assert.deepEqual(rowsIn(tablesIn(tall)), middle.map(row => row.map(cell => cell.join(' ')).join(' | ')));
    const { parsed: stretched } = await convertPdf(buildPdf([draw(middle, { isJustified: true })]));
    assert.deepEqual(rowsIn(tablesIn(stretched)), middle.map(row => row.map(cell => cell.join(' ')).join(' | ')));
});

test('the rows one text at the left goes for stay apart, and a list in two levels is no table', async () => {
    const draw = (xs, rows) => {
        const page = new PdfPage();
        let y = 100;
        for (const cells of rows) {
            cells.forEach((cell, i) => [].concat(cell).forEach((text, k) => page.text(xs[i], y + k * 13, text, { size: 11 })));
            y += Math.max(...cells.map(cell => [].concat(cell).length)) * 13 + 6;
        }
        return page;
    };
    const wrapped = ['Ocak ayı bedeli', 've gideri'];
    const rows = [['Yıl', 'Ay', 'Tutar'], ['2023', wrapped, ['5.000,00 TL', 'ödenmedi']], ['', 'Şubat', '6.000,00 TL'], ['', 'Mart', '7.000,00 TL'],
        ['2024', wrapped, ['8.000,00 TL', 'ödenmedi']], ['', 'Şubat', '9.000,00 TL'], ['2025', 'Ocak', '3.000,00 TL']];
    const { parsed } = await convertPdf(buildPdf([draw([72, 160, 300], rows)]));
    assert.deepEqual(rowsIn(tablesIn(parsed)), rows.map(row => row.map(cell => [].concat(cell).join(' ')).join(' | ')));
    const text = name => [`${name} taşınmazı teslim eder ve bu hususta`, 'ayrıca tutanak düzenlenir.'];
    const list = [['1.', 'a)', text('Kiraya')], ['', 'b)', text('Kiracı')], ['2.', 'a)', text('Malik')], ['3.', 'a)', text('Kefil')]];
    assert.equal(tablesIn((await convertPdf(buildPdf([draw([72, 108, 144], list)]))).parsed).length, 0);
    // Parties close under each other, of which only what stands behind the colon goes on: lines with tabs
    const page = new PdfPage();
    const parties = [[100, 'ADRES', 'Örnek Mah. Deneme Cad. No: 67 Daire: 7'], [116, '', 'Merkez / Ankara'], [132, 'VEKİLİ', 'Av. Ad Soyad'], [148, 'DAVALI', 'Örnek Turizm Ltd.'],
        [170, 'KONU', 'Örnek Turizm Ltd. ile düzenlenen protokol ve'], [186, '', 'teslimin geciktiği iddiası hakkındadır'], [208, 'DAVACI', 'Can Er'], [230, 'DAVA DEĞERİ', '871,78 TL']];
    for (const [y, label, value] of parties) (label ? page.text(72, y, label).text(205, y, ':') : page).text(228, y, value);
    const { parsed: petition } = await convertPdf(buildPdf([page]));
    assert.equal(tablesIn(petition).length, 0);
    for (const line of ['VEKİLİ→:→Av. Ad Soyad', 'DAVALI→:→Örnek Turizm Ltd.', 'DAVACI→:→Can Er']) assert.ok(texts(petition.elements).includes(line), line);
});

test('a ragged note under a justified text stays one paragraph over the end of a sentence', async () => {
    const pages = [0, 1, 2].map(i => {
        const page = new PdfPage();
        run(page, prose(`Metin${i}`, 460).split(' '), 90, 690);
        return page;
    });
    pages[0].line(72, 706, 216, 706);
    const note = ['Birinci cümle burada biter ve satırda yalnızca küçük bir boşluk kalır, sonraki kelime sığmaz.', 'Paylaştırılamayacağından yeni satıra geçen cümle de aynı dipnotundur.'];
    const room = 523 - 77 - widthOf(note[0], 10);
    assert.ok(room > 4 && room < widthOf('Paylaştırılamayacağından', 10), String(room));
    pages[0].text(72, 716, '1', { size: 6 }).text(77, 720, note[0], { size: 10 }).text(72, 732, note[1], { size: 10 }).text(72, 740, '2', { size: 6 }).text(77, 744, 'İkinci dipnot.', { size: 10 });
    const { parsed } = await convertPdf(buildPdf(pages));
    const notes = Array.from(parsed.elements).slice(-2);
    assert.deepEqual(Array.from(notes, textOf), [`1 ${note.join(' ')}`, '2 İkinci dipnot.']);
    assert.equal(notes[0].alignment, 'left');
});

test('a column is as wide as its longest word needs beside the margins of a cell', async () => {
    const amount = '118.480,25';
    const narrow = 523 - widthOf(amount, 11) - 4;
    const widthsOf = async (at, second = 'Depo kirası') => {
        const rows = [['Tarih', 'Açıklama', 'Tutar'], ['04.01.2025', 'Çeşitli gider', amount], ['11.02.2025', second, '230.915,00']];
        const page = new PdfPage().table([72, 170, at, 523], [100, 118, 136, 154], rows.map(row => row.slice(0, 2)), { size: 11 });
        rows.forEach((row, i) => page.right(521, 112 + i * 18, row[2], { size: 11 }));
        return Array.from(tablesIn((await convertPdf(buildPdf([page]))).parsed)[0].columnWidths);
    };
    const widths = await widthsOf(narrow);
    assert.ok(widths[2] >= widthOf(amount, 11) + 11, String(widths));
    assert.ok(Math.abs(widths.reduce((a, b) => a + b) - 451) < 0.5, String(widths));
    assert.ok(widths[0] >= widthOf('04.01.2025', 11) + 11, String(widths));
    // Columns with enough room keep what they have
    assert.deepEqual(await widthsOf(420), [98, 250, 103]);
    // One with a picture has none to give
    const page = new PdfPage().table([72, 112, 300, 360, 523], [100, 140, 180], [['', 'Açıklama'], ['', 'İkinci']], { size: 10 });
    for (const y of [102, 142]) page.image(74, y, 110, y + 36).right(359, y + 10, '1.118.480,25', { size: 10 });
    const [first, , third] = tablesIn((await convertPdf(buildPdf([page]))).parsed)[0].columnWidths;
    assert.equal(first, 40);
    assert.ok(third >= widthOf('1.118.480,25', 10) + 11, String(third));
});

test('rows with a line under each make one table with the first of them and the heading over it', async () => {
    const xs = [77, 300, 420, 518];
    const rows = [['Hizmet', 'Adet', 'Birim', 'Tutar'], ['Sözleşme incelemesi', '2', '1.750,00', '3.500,00'], ['İhtarname', '1', '4.200,00', '4.200,00'],
        ['Görüşme', '3', '2.900,00', '8.700,00'], ['Kırtasiye', '1', '615,40', '615,40']];
    const draw = ({ hasBand = true, hasPieces = false, before = 'Aşağıdaki kalemler için ücret kararlaştırılmıştır.', from = 0 } = {}) => {
        const page = new PdfPage().text(72, 80, before);
        // Whole, or in a piece for each cell
        const edges = hasPieces ? [72, 270, 380, 450, 523] : [72, 523];
        if (hasBand) edges.slice(1).forEach((x, i) => page.fill(edges[i], 100, x, 120, '0.2 0.3 0.5'));
        rows.slice(from).forEach((row, i) => {
            const y = 113 + (i + from) * 20;
            const color = i + from === 0 && hasBand ? { size: 10, color: '1 1 1' } : { size: 10 };
            row.forEach((text, k) => (k === 0 ? page.text(xs[0], y, text, color) : page.right(xs[k], y, text, color)));
            if (i + from > 0) page.line(72, y + 7, 523, y + 7);
        });
        return page.text(72, 240, 'Ödeme peşin yapılır.');
    };
    const shown = rows.map(row => row.join(' | '));
    const banded = (await convertPdf(buildPdf([draw()]))).parsed;
    const [table, ...more] = tablesIn(banded);
    assert.equal(more.length, 0);
    assert.deepEqual(rowsIn([table]), shown);
    assert.ok(Array.from(table.rows[0].cells).every(cell => /^#?334[CD]80$/i.test(cell.bgColor)), String(table.rows[0].cells[0].bgColor));
    assert.deepEqual(rowsIn(tablesIn((await convertPdf(buildPdf([draw({ hasPieces: true })]))).parsed)), shown);
    // Without a band the row over the first line is one, and a sentence over it isn't
    const plain = (await convertPdf(buildPdf([draw({ hasBand: false, from: 1 })]))).parsed;
    assert.deepEqual(rowsIn(tablesIn(plain)), shown.slice(1));
    assert.match(texts(plain.elements)[0], /^Aşağıdaki kalemler/);
});

test('a header\'s text that ends past the body\'s right edge stands at the right', async () => {
    const headerOf = async extra => (await convertPdf(buildPdf(runningPages(3, extra)))).parsed.header;
    const [alone] = await headerOf(page => page.right(529, 40, 'Örnek Sokak Arşiv Notları', { size: 9 }));
    assert.equal(alone.alignment, 'right');
    const [beside] = await headerOf(page => page.text(72, 40, 'Örnek Arşiv', { size: 9 }).right(536, 40, 'Dosya: 2025/77 Talimat', { size: 9 }));
    const [stop, ...others] = Array.from(beside.tabStops);
    assert.equal(others.length, 0);
    assert.ok(stop.alignment === 2 && Math.abs(stop.position - 451) < 2, JSON.stringify(stop));
    // Lines that start level there are set by their start
    const lines = await headerOf(page => page.text(420, 30, 'Örnek Sokak Arşivi Notları', { size: 9 }).text(420, 42, 'Kat 2', { size: 9 }));
    assert.ok(Array.from(lines).filter(line => line.runs.length > 0).every(({ alignment }) => alignment === 'left'));
});

test('table lines painted with a pattern are lines, in its color', async () => {
    const rows = [['Ad', 'Tutar'], ['Ali Kaya', '2.350,00'], ['Can Er', '1.150,00']];
    const [xs, ys] = [[72, 252, 432], [100, 120, 140, 160]];
    const up = y => 841.89 - y;
    const tablesWith = async (data, isFilled) => {
        const page = new PdfPage();
        rows.forEach((row, i) => row.forEach((text, k) => page.text(xs[k] + 5, ys[i] + 14, text, { size: 11 })));
        const lines = [...ys.map(y => [xs[0], y, xs[2], y]), ...xs.map(x => [x, ys[0], x, ys[3]])];
        page.raw(`q /Pattern cs /Pattern CS /Ti scn /Ti SCN 0.75 w ${lines.map(([x0, y0, x1, y1]) => (isFilled
            ? `${x0} ${up(y1)} ${Math.max(x1 - x0, 0.75)} ${Math.max(y1 - y0, 0.75)} re f` : `${x0} ${up(y0)} m ${x1} ${up(y1)} l S`)).join(' ')} Q`);
        const tile = { dictionary: '/PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>', data };
        return tablesIn((await convertPdf(buildPdf([page], { objects: { tile }, resources: '/Pattern << /Ti @tile >>' }))).parsed);
    };
    for (const isFilled of [false, true]) {
        const [table] = await tablesWith('0.2 0.3 0.5 rg 0 0 10 10 re f', isFilled);
        assert.deepEqual(rowsIn([table]), rows.map(row => row.join(' | ')));
        assert.match(table.rows[0].cells[0].borders.top.color, /^334[CD]80$/);
        assert.equal((await tablesWith('1 g 0 0 10 10 re f', isFilled)).length, 0);
    }
});

test('a numbered list in the column beside another text is no table', async () => {
    const page = new PdfPage();
    run(page, prose('Sağdaki', 160).split(' '), 90, 600, { left: 311, right: 523, size: 11, isRagged: true });
    let y = 90;
    for (let i = 1; i < 7; i++) {
        page.text(72, y, `${i})`, { size: 11 });
        y = 2 + run(page, prose(`Madde${i}`, 24).split(' '), y, 700, { left: 93, right: 285, size: 11, isRagged: true });
    }
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.equal(tablesIn(parsed).length, 0);
    const shown = texts(parsed.elements).join(' ');
    assert.ok(shown.includes('6)') && shown.indexOf('6)') < shown.indexOf('Sağdaki'), shown.slice(0, 400));
});

test('a line that repeats in the outer half of the top margin is the header, however close the text begins', async () => {
    const pages = [0, 1, 2].map(number => {
        const page = new PdfPage().centered(30, 'Örnek Tarım Ürünleri Hukuk Birimi', { size: 10 });
        const last = page.paragraph(50, `${number + 1}. sayfada ${Array(number === 1 ? 12 : 36).fill('tarafların sunduğu belgeler incelenmiştir ve').join(' ')} karar verilmiştir.`, { size: 10, leading: 20 });
        return page.text(72, last, `Bu sayfa ${['burada', 'orada', 'şimdi'][number]} biter.`, { size: 10 });
    });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.ok(!JSON.stringify(parsed.elements.map(({ runs }) => runs && runs.map(({ text }) => text).join(''))).includes('Hukuk Birimi'));
});

test('the page number beside an address that goes on in the next line with its own number is the page\'s', async () => {
    const pages = runningPages(3, (page, i) => page.text(72, 800, 'Örnek Mah. Çiçek Cad. No:', { size: 10 }).text(518, 800, String(i + 1), { size: 10 }).text(72, 811, '152 K: 3 Örnekköy', { size: 10 }), { bottom: 740 });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.ok(!texts(parsed.elements).join(' ').includes('Çiçek'), texts(parsed.elements).join(' ').slice(-200));
});

test('the rest of a row in a frame under the heading written again keeps the columns of the page before', async () => {
    const [left, middle, right] = [72, 200, 522];
    const heading = (page, y) => page.text(110, y, 'Başlık', { font: 'B', size: 11 }).text(320, y, 'Değerlendirme', { font: 'B', size: 11 });
    const first = new PdfPage();
    first.paragraph(90, prose('Taraflar', 60));
    first.line(left, 560, right, 560).line(left, 580, right, 580).line(left, 760, right, 760).line(left, 560, left, 760).line(right, 560, right, 760);
    heading(first, 574);
    const rows = [['Teslim', ['Belgeler süresinde sunulmuş ve taraflara tebliğ', 'edilmiştir.']], ['Bedel', ['Ödenen bedelin tamamı kayıtlara geçirilmiş olup', 'fark bulunmamaktadır.']],
        ['Süre', ['Sürenin dolduğu ve ihtarın yapılmadığı açıkça', 'anlaşılmıştır.']], ['Çözüm', ['Anlaşma sağlanmış ancak bu yöndeki yeni bir tarih']]];
    let y = 596;
    for (const [label, lines] of rows) {
        first.text(left + 6, y, label, { font: 'B', size: 11 });
        lines.forEach((line, i) => first.text(middle + 6, y + i * 16, line, { size: 11 }));
        y += lines.length * 16 + 12;
        if (label !== 'Çözüm') first.line(left, y - 13, right, y - 13);
    }
    const second = new PdfPage().line(left, 72, right, 72).line(left, 108, right, 108).line(left, 72, left, 108).line(right, 72, right, 108);
    heading(second, 86);
    second.text(middle + 6, 102, 'belirlenmemiştir.', { size: 11 }).paragraph(150, prose('Kiracı', 60));
    const { parsed } = await convertPdf(buildPdf([first, second]));
    const shown = texts(parsed.elements).join(' ');
    assert.equal(shown.split('Değerlendirme').length, 2, shown);
    assert.match(shown, /Çözüm \| [^|\]]*belirlenmemiştir\./);
});

/** A table of a label and a text in each row, ruled only under its heading and rows: [label, lines] each */
function underlinedRows(page, y, rows, { left = 72, middle = 200, right = 522, isLastOpen = true } = {}) {
    page.text(110, y - 5, 'Başlık', { font: 'B', size: 11 }).text(320, y - 5, 'Değerlendirme', { font: 'B', size: 11 }).line(left, y, right, y);
    rows.forEach(([label, lines], k) => {
        if (label) page.text(left + 6, y + 14, label, { font: 'B', size: 11 });
        lines.forEach((line, i) => page.text(middle + 6, y + 14 + i * 14, line, { size: 11 }));
        y += lines.length * 14 + 6;
        if (!isLastOpen || k < rows.length - 1) page.line(left, y, right, y);
    });
    return y;
}

const LONG_LINES = ['Tarafların sunduğu belgeler incelenmiş ve kayıtlara', 'geçirilmiş, buna karşılık bedelin ödenmediği açıkça', 'anlaşılmıştır.'];

test('the last row of a table, of several lines and without a line under it, is a row like the others', async () => {
    const page = new PdfPage();
    const end = underlinedRows(page, 100, [['Teslim', LONG_LINES], ['Bedel', LONG_LINES], ['Süre', LONG_LINES]]);
    page.paragraph(end + 22, prose('Kiracı', 60));
    const { parsed } = await convertPdf(buildPdf([page]));
    const [table, ...rest] = texts(parsed.elements);
    assert.ok(table.endsWith(`Süre | ${LONG_LINES.join(' ')}]`), table);
    assert.equal(rest.length, 1);
});

test('a table ruled only across goes on under its heading written again, though its first row has no label there', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    first.paragraph(90, prose('Taraflar', 60));
    underlinedRows(first, 620, [['Teslim', LONG_LINES], ['Bedel', LONG_LINES], ['Süre', LONG_LINES.slice(0, 2)]]);
    const end = underlinedRows(second, 100, [['', LONG_LINES.slice(2)]], { isLastOpen: false });
    second.paragraph(end + 40, prose('Kiracı', 60));
    const shown = texts((await convertPdf(buildPdf([first, second]))).parsed.elements).join(' ');
    assert.equal(shown.split('Değerlendirme').length, 2, shown);
    assert.ok(shown.includes(`Süre | ${LONG_LINES.join(' ')}`), shown);
});

test('the source under a table at a page\'s foot is no rest of the footnote of the page before', async () => {
    const first = new PdfPage();
    run(first, prose('Taraflar', 400).split(' '), 90, 690);
    first.line(72, 730, 216, 730).text(72, 741, '1', { size: 6 }).text(76, 744, 'Örnek yazar, Örnek kitap, sayfa 12 ve devamı', { size: 10 });
    const second = new PdfPage();
    run(second, prose('Kiracı', 300).split(' '), 90, 600);
    second.table([72, 200, 522], [640, 664, 688, 712], [['Belge', 'Tarih'], ['İhtar', '01.02.2024'], ['Fatura', '03.04.2024']], { size: 10 }).text(72, 726, 'Kaynak: dosyadaki belgeler', { size: 10 });
    const third = new PdfPage();
    run(third, prose('Kiralayan', 200).split(' '), 90, 600);
    const shown = texts((await convertPdf(buildPdf([first, second, third]))).parsed.elements).join(' ');
    assert.ok(shown.indexOf('Fatura') < shown.indexOf('Kaynak:') && shown.indexOf('Kaynak:') < shown.indexOf('Kiralayan'), shown.slice(-900));
});

test('the end of a small quotation alone at the top of the next page is no header', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    run(first, prose('Başlangıç', 500).split(' '), 90, 690);
    const quote = prose('Alıntı', 60).split(' ');
    const rest = [];
    let y = 712;
    for (let i = 0; quote.length > 0; i++) {
        const line = [];
        while (quote.length > 0 && widthOf([...line, quote[0]].join(' '), 10) <= 400) line.push(quote.shift());
        if (i < 3) first.text(100, y + i * 13, line.join(' '), { size: 10 });
        else rest.push(line.join(' '));
    }
    rest.forEach((line, i) => second.text(100, 72 + i * 13, line, { size: 10 }));
    run(second, prose('Kiracı', 200).split(' '), 72 + rest.length * 13 + 24, 700);
    const all = texts((await convertPdf(buildPdf([first, second]))).parsed.elements);
    assert.equal(all.length, 3, all.map(text => text.slice(0, 40)).join('|'));
});

test('a page of nothing but the rest of a quotation keeps the margins of the others', async () => {
    const [first, second, third] = [new PdfPage(), new PdfPage(), new PdfPage()];
    run(first, prose('Başlangıç', 500).split(' '), 90, 740);
    second.paragraph(90, prose('Alıntı', 75), { left: 112, right: 500, size: 9, justify: true });
    run(third, prose('Kiracı', 300).split(' '), 90, 740);
    const { parsed } = await convertPdf(buildPdf([first, second, third]));
    const quotation = Array.from(parsed.elements).find(({ runs }) => runs && Array.from(runs).some(({ text }) => text && text.startsWith('Alıntı')));
    assert.ok(quotation.leftIndent > 30, `${quotation.leftIndent}`);
});

test('the header with a line under it is no row of a table that goes on from the page before', async () => {
    const pages = [new PdfPage(), new PdfPage(), new PdfPage()];
    for (const page of pages) page.text(72, 35, 'Ref: 889-48', { size: 8 }).text(440, 35, 'Örnek Yazılım', { size: 8 }).line(72, 39, 523, 39);
    run(pages[0], prose('Taraflar', 500).split(' '), 90, 740);
    run(pages[1], prose('Kiracı', 420).split(' '), 90, 660);
    const xs = [72, 150, 300, 523];
    pages[1].table(xs, [700, 720, 740], [['Sıra', 'Plaka', 'Durum'], ['1', '34 ABC 01', 'Hasarsız']], { size: 10 });
    pages[2].table(xs, [90, 110, 130, 150], [['Sıra', 'Plaka', 'Durum'], ['2', '34 ABC 02', 'Kusurlu'], ['3', '34 ABC 03', 'Onarımda']], { size: 10 });
    run(pages[2], prose('Kiralayan', 200).split(' '), 180, 600);
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.ok(!texts(parsed.elements).join(' ').includes('889-48'), texts(parsed.elements).join(' ').slice(-600));
});

test('the last line of a second column goes on over the page, however far it is under the one before', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    const row = i => [`Tarafların sunduğu belgeler ${i} ayrıca`, `incelenmiş ve sözleşme bedeli ${i} için`];
    for (let i = 0; i < 31; i++) row(i).forEach((text, k) => (k || i < 28) && first.text(k ? 313 : 72, 90 + i * 22 - (k ? 0 : 8), text, { size: 11 }));
    second.text(72, 90, 'gündeme getirmiştir ve karar verilmiştir', { size: 11 });
    for (let i = 1; i < 25; i++) row(i + 40).forEach((text, k) => second.text(k ? 313 : 72, 90 + i * 22, text, { size: 11 }));
    const all = texts((await convertPdf(buildPdf([first, second]))).parsed.elements).join(' ');
    assert.ok(all.includes('bedeli 30 için gündeme'), all.slice(-2200, -900));
});

test('a heading in the middle of the tables under it is centered, where nothing else shows the right margin', async () => {
    const page = new PdfPage();
    // Margins of 45 and 78 points
    page.text(281 - widthOf('EK-1 LİSTE', 12) / 2, 60, 'EK-1 LİSTE', { font: 'B' });
    for (const top of [90, 200]) {
        for (let r = 0; r <= 3; r++) page.line(45, top + r * 22, 517, top + r * 22);
        for (const x of [45, 281, 517]) page.line(x, top, x, top + 66);
        for (let r = 0; r < 3; r++) page.text(50, top + 15 + r * 22, `Kayıt ${r}`).text(286, top + 15 + r * 22, `Tutar ${r}`);
    }
    page.text(45, 185, '1. Tanımlar').text(45, 300, '2. Süreler');
    const { parsed } = await convertPdf(buildPdf([page]));
    const [heading] = parsed.elements;
    assert.deepEqual([textOf(heading), heading.alignment, heading.leftIndent || 0], ['EK-1 LİSTE', 'center', 0]);
    assert.ok(Math.abs(parsed.pageSetup.rightMargin - 78) < 2, String(parsed.pageSetup.rightMargin));
});

test('a title in the middle over the line of a footer is centered, though the margins differ and the line left the text', async () => {
    const short = page => ['Birinci kısa paragraf burada biter.', 'İkinci paragraf biraz daha uzundur ama o da kısa kalır.', 'Üçüncü paragraf.']
        .forEach((text, i) => page.text(50, 110 + i * 34, text));
    // Lines that wrapped fit the margin that mirrors the left one as well: they end up to 10 points before it
    const ragged = page => {
        for (let i = 0; i < 4; i++) page.text(50, 110 + i * 16, 'o'.repeat(20) + ' ' + 'o'.repeat(20) + ' ' + 'o'.repeat([41, 40, 39, 9][i]));
    };
    // No line of text shows the right margin
    for (const [body, right] of [[short, 80], [ragged, 40]]) {
        const page = new PdfPage();
        const middle = (50 + 595.28 - right) / 2;
        page.text(middle - widthOf('ÖRNEK BEYAN BAŞLIĞI', 12) / 2, 70, 'ÖRNEK BEYAN BAŞLIĞI', { font: 'B' });
        body(page);
        page.line(50, 800, 595.28 - right, 800).text(50, 812, 'Örnek Cad. No: 5', { size: 9 });
        const { parsed } = await convertPdf(buildPdf([page]));
        const [title] = parsed.elements;
        assert.deepEqual(texts(parsed.footer).slice(1), ['Örnek Cad. No: 5']);
        assert.deepEqual([textOf(title), title.alignment, title.leftIndent || 0], ['ÖRNEK BEYAN BAŞLIĞI', 'center', 0], String(right));
        assert.ok(Math.abs(parsed.pageSetup.rightMargin - right) < 2, String(parsed.pageSetup.rightMargin));
    }
});

test('a title in the middle over a footer with a text at each end is centered, though the margins differ', async () => {
    const page = new PdfPage();
    // Margins of 50 and 40 points; the text ends further from the edge
    const middle = (50 + 555.28) / 2;
    page.text(middle - widthOf('ÖRNEK BEYAN BAŞLIĞI', 12) / 2, 70, 'ÖRNEK BEYAN BAŞLIĞI', { font: 'B' });
    ['Birinci kısa paragraf burada biter.', 'İkinci paragraf biraz daha uzundur ama o da kısa kalır.', 'Üçüncü paragraf.'].forEach((text, i) => page.text(50, 110 + i * 34, text));
    page.text(50, 815, 'İmza', { size: 9 }).text(555.28 - widthOf('İmza', 9), 815, 'İmza', { size: 9 });
    const { parsed } = await convertPdf(buildPdf([page]));
    const [title] = parsed.elements;
    assert.equal(parsed.footer.length, 1);
    assert.deepEqual([textOf(title), title.alignment, title.leftIndent || 0], ['ÖRNEK BEYAN BAŞLIĞI', 'center', 0]);
    assert.ok(Math.abs(parsed.pageSetup.rightMargin - 40) < 2, String(parsed.pageSetup.rightMargin));
});

test('a sentence alone on its page that ends as far from the edge as it is indented is indented like those of the other pages', async () => {
    const pages = [new PdfPage(), new PdfPage()];
    // The text goes from 50 to 545, by its longest lines
    const wide = 'Aynı gün taraflar yerinde bir araya gelerek ölçüm sonuçlarını';
    for (let i = 0; i < 4; i++) pages[0].text(71, 80 + i * 60, wide, { size: 474 / widthOf(wide, 1) }).text(50, 96 + i * 60, 'birlikte imzalamıştır.', { size: 474 / widthOf(wide, 1) });
    const text = 'Aynı gün taraflar yerinde yeniden bir araya gelmiştir.';
    pages[1].text(71, 80, text, { size: 453 / widthOf(text, 1) });
    const { parsed } = await convertPdf(buildPdf(pages));
    const last = parsed.elements.findLast(({ type }) => type === 'paragraph');
    assert.equal(textOf(last), text);
    assert.notEqual(last.alignment, 'center');
    assert.ok(Math.abs((last.leftIndent || 0) + (last.firstLineIndent || 0) - 21) < 2);
});

test('titles over one another in the middle show the right margin where a table\'s texts are justified up to less', async () => {
    const page = new PdfPage();
    const [left, right, size] = [103, 514, 10];
    const title = (y, text) => page.text((left + right - widthOf(text, 12, 'B')) / 2, y, text, { font: 'B' });
    const cell = (y, lines) => lines.forEach((text, i) => page.text(230, y + i * 13, text, { size, wordSpacing: i < lines.length - 1 ? (507 - 230 - widthOf(text, size)) / (text.split(' ').length - 1) : 0 }));
    title(80, 'ÖRNEK TESPİT VE HESAP ÇİZELGELERİ');
    ['Tarafların sunduğu belgeler incelenmiş ve sözleşmenin feshine dair ihtar', 'süresinde gönderilmiş, tutanakların birer örneği verilmiş ancak sonuç', 'alınamamıştır.'].forEach((text, i) => page.text(left, 110 + i * 13, text, { size }));
    title(180, 'Madde 1 - Örnek Çalışma');
    let y = 200;
    for (const label of ['Bildirimler', 'Ödeme Planı', 'Yıllık İzin', 'Hesaplama']) {
        page.text(left + 5, y, label, { size, font: 'B' });
        cell(y, ['Örnek heyet kamera görüntülerini iş saatinde', 'almış ve bir örneğini saklamış olup bu konuda', 'tutanak düzenlenmiştir.']);
        y += 46;
    }
    title(y + 10, 'Madde 2 - Örnek Yükümlülüğü ve Sonuçları');
    page.text(left, y + 40, 'Deneme beyanı kabul edilmiştir.', { size });
    const { parsed } = await convertPdf(buildPdf([page]));
    const titles = Array.from(parsed.elements).filter(element => element.type === 'paragraph' && /^(ÖRNEK|Madde)/.test(textOf(element)));
    assert.deepEqual(titles.map(({ alignment }) => alignment), ['center', 'center', 'center'], String(parsed.pageSetup.rightMargin));
    assert.ok(Math.abs(parsed.pageSetup.rightMargin - (595.28 - right)) < 1.5, String(parsed.pageSetup.rightMargin));
});

test('a last page of quotations over a date and a signature at the right keeps the margins of the others', async () => {
    const [first, second, third] = [new PdfPage(), new PdfPage(), new PdfPage()];
    run(first, prose('Başlangıç', 500).split(' '), 90, 740);
    run(second, prose('Kiracı', 500).split(' '), 90, 740);
    third.text(90, 80, 'I. ÖRNEK BAŞLIK', { font: 'B', size: 14 });
    let y = 110;
    for (const start of ['Alıntı', 'Aktarma']) y = third.paragraph(y, prose(start, 60), { left: 112, right: 500, size: 10, justify: true }) + 14;
    for (const text of ['18.04.2010', 'Bilirkişi', 'Av. Örnek Kişi']) third.right(523, y += 20, text);
    const { parsed } = await convertPdf(buildPdf([first, second, third]));
    const named = start => Array.from(parsed.elements).find(({ runs }) => runs && Array.from(runs).some(({ text }) => text && text.startsWith(start)));
    for (const start of ['Alıntı', 'Aktarma']) assert.ok(named(start).leftIndent > 30, `${start} ${named(start).leftIndent}`);
});

test('a table goes on over a page whose foot had no room for its next row, though its other rows are low', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    const size = 11;
    const xs = [72, 190, 523];
    first.paragraph(90, prose('Metin', 300));
    const write = (page, ys, rows) => {
        for (const y of ys) page.line(xs[0], y, xs[2], y);
        for (const x of xs) page.line(x, ys[0], x, ys[ys.length - 1]);
        rows.forEach(([label, text], i) => {
            page.text(77, ys[i] + 13, label, { size, font: 'B' });
            if (i === 0) page.text(195, ys[i] + 13, text, { size, font: 'B' });
            else page.paragraph(ys[i] + 13, text, { left: 195, right: 518, size, leading: 15 });
        });
    };
    write(first, [574, 592, 610], [['Başlık', 'Değerlendirme'], ['Süre', 'On iki ay.']]);
    write(second, [72, 90, 250, 268, 286, 304, 322, 340], [['Başlık', 'Değerlendirme'], ['Ceza Koşulu', prose('Taraflar', 90)],
        ...['Mücbir Sebepler', 'Gizlilik', 'Bildirimler', 'Fesih', 'Yetki'].map(label => [label, 'Uygulanır.'])]);
    second.paragraph(380, prose('Kiracı', 60));
    const tables = tablesIn((await convertPdf(buildPdf([first, second]))).parsed);
    assert.equal(tables.length, 1);
    assert.equal(tables[0].rows.length, 8);
});

test('the line over a footer, as wide as the tables over it, is neither a table\'s nor a blank between its pages', async () => {
    const pages = [new PdfPage(), new PdfPage()];
    const size = 10;
    const write = (page, ys, rows) => rows.forEach((row, i) => {
        if (i === 0) page.line(72, ys[0], 523, ys[0]);
        page.line(72, ys[i + 1], 523, ys[i + 1]);
        row.forEach((text, k) => page.text([80, 200, 400][k], ys[i] + 13, text, { size, font: i === 0 ? 'B' : 'T' }));
    });
    const heading = ['Taraf', 'Delil', 'Durumu'];
    for (const page of pages) page.line(72, 790, 523, 790).text(72, 804, 'İmza', { size }).right(523, 804, 'İmza', { size });
    pages[0].paragraph(90, prose('Metin', 380));
    write(pages[0], [690, 708, 726], [heading, ['Davalı', 'Vergi levhası', 'Celp edilecek']]);
    write(pages[1], [72, 90, 108, 126], [heading, ['Davacı', 'Kira sözleşmesi', 'Sunuldu'], ['Davacı', 'Mesaj dökümü', 'Sunuldu']]);
    pages[1].paragraph(170, prose('Kiracı', 40));
    // One with lines only between its rows
    [['Adresi', 'Zafer Mahallesi, İstasyon Sokak'], ['Kefil', 'Yok'], ['Bedeli', '26.150,78 TL'], ['Cinsi', 'Mesken']].forEach(([label, value], i) => {
        const page = pages[1].text(79, 400 + i * 18, label, { size, font: 'B' }).text(215, 400 + i * 18, value, { size });
        if (i < 3) page.line(72, 405 + i * 18, 523, 405 + i * 18);
    });
    pages[1].text(72, 466, '* Tutarlara KDV dâhil değildir.', { size: 9 });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.deepEqual(tablesIn(parsed).map(({ rows }) => rows.length), [4, 4]);
    const all = texts(parsed.elements);
    assert.ok(!all.some(text => text.includes('____')) && all.includes('* Tutarlara KDV dâhil değildir.'), all.join('\n').slice(-900));
});

test('a name broken by the page\'s end over a line drawn again stays in its cell', async () => {
    const pages = [new PdfPage(), new PdfPage()];
    const size = 11;
    const xs = [77, 150, 320, 402];
    pages[0].paragraph(80, prose('Metin', 380));
    const rows = [['Kâtip', 'Ayşe Örnek', 'Süre', '2 hafta'], ['Tarihi', '19 Şubat 2015', 'Dosya No', '2015/509'], ['Talep', '542,12 TL', 'Celse', '4'], ['Harç', '570,95 TL', 'Taraf', 'Deneme Konut Yapı']];
    rows.forEach((row, i) => {
        const y = 690 + i * 20;
        row.forEach((text, k) => pages[0].text(xs[k], y, text, { size, font: k % 2 ? 'T' : 'B' }));
        pages[0].line(72, y - 14, 523, y - 14);
    });
    pages[1].line(72, 72, 523, 72).text(402, 85, 'Kooperatifi Şubesi', { size }).paragraph(120, prose('Kiracı', 60));
    const { parsed } = await convertPdf(buildPdf(pages));
    const all = texts(parsed.elements);
    assert.ok(!all.some(text => text.includes('____')), all.join('\n').slice(-900));
    const [table] = tablesIn(parsed);
    assert.equal(table.rows.length, 4);
    assert.ok(all.some(text => text.includes('| Deneme Konut Yapı Kooperatifi Şubesi]')), all.slice(-8).join('\n'));
});

test('the line a page starts with again over the rest of a row is no blank in its sentence', async () => {
    const pages = [new PdfPage(), new PdfPage()];
    const size = 9;
    pages[0].paragraph(80, prose('Metin', 380), { right: 430 });
    pages[0].line(72, 740, 430, 740).text(77, 751, '13-10-2023', { size, font: 'B' }).text(155, 751, 'Bu nedenle kurul üyesi internet sitesindeki yazıyı bu kez önceden', { size });
    pages[1].line(72, 72, 430, 72).text(155, 83, 'haber vererek reddetmiştir.', { size }).text(155, 97, 'İcra memuru tapu senedini onay alınmadan ödememiştir.', { size });
    pages[1].text(77, 110, '19/01/2020', { size, font: 'B' }).text(155, 110, 'Noter kâtibi anahtarları reddetmiştir.', { size }).line(72, 116, 430, 116).paragraph(150, prose('Kiracı', 60), { right: 430 });
    const { parsed } = await convertPdf(buildPdf(pages));
    const all = texts(parsed.elements);
    assert.ok(all.some(text => text.includes('önceden haber vererek')) && !all.some(text => text.includes('____')), all.slice(-7).join('\n'));
});

test('a list between a table\'s last line and the line under a title is no row', async () => {
    const page = new PdfPage();
    const size = 11;
    page.line(72, 100, 523, 100).line(72, 126, 523, 126);
    ['Ağustos 2015', '21.620,65', '20.723,43', '981,26'].forEach((text, k) => page.text([76, 200, 320, 440][k], 116, text, { size }));
    let y = 150;
    for (const start of ['Zamanaşımı:', 'Bildirimler:', 'Tanıklar:']) {
        page.text(72, y, '-', { size });
        y = page.paragraph(y, prose(start, 30), { left: 90, right: 523, size, justify: true }) + 6;
    }
    page.centered(y + 14, 'Manevi Tazminat', { size, font: 'B' }).line(72, y + 20, 523, y + 20).paragraph(y + 50, prose('Metin', 30), { size });
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.ok(tablesIn(parsed).every(({ rows }) => rows.length < 2));
    assert.ok(texts(parsed.elements).some(text => /^-.*Bildirimler: /.test(text)), texts(parsed.elements).join('\n'));
});

test('what only the page before shows to be a table is one part\'s of a page read in columns', () => {
    const { PdfParser } = loadConverter();
    const lineAt = (y, column) => ({ y, size: 10, x0: 60, x1: 200, text: 'Örnek', words: [], column });
    const lines = [lineAt(85, 'a'), lineAt(85, 'b'), lineAt(300, undefined)];
    const rule = (at, from, to, horizontal) => ({ at, from, to, horizontal, virtual: true });
    const across = [70, 100].map(at => ({ at, rules: [rule(at, 50, 540, true)] }));
    const down = [50, 200, 540].map(at => ({ at, rules: [rule(at, 70, 100, false)] }));
    const end = { x0: 50, x1: 540, y0: 70, y1: 100, xs: [50, 200, 540], ys: [70, 100], across, down, rules: [], inner: [], cells: [] };
    const columns = [{ key: 'a' }, { key: 'b' }].map((own, i) => ({ ...own, x0: 50 + i * 250, x1: 290 + i * 250, y0: 70, y1: 100 }));
    const page = { number: 2, width: 595, height: 842, chars: [], lines, rules: [], fills: [], sets: [{ columns, y0: 70, y1: 100, top: 70, bottom: 100 }], end, area: { left: 50, right: 540 } };
    assert.equal(new PdfParser().tablesOf(page).length, 1);
});
