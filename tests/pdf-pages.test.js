const { test } = require('node:test');
const assert = require('node:assert/strict');
const { PdfPage, buildPdf, convertPdf, widthOf } = require('./helpers/pdf');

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
let seed = 0;
/** A sentence of `count` words, another one each time, that names itself */
const prose = (name, count = 60) => [name, ...Array.from({ length: count - 2 }, (_, i) => WORDS[(seed = (seed * 7 + i + 3) % 1009) % WORDS.length]), 'sonu.'].join(' ');

/** Running text set justified between left and right: draws lines from `y` down to `bottom` and gives back the words left */
function run(page, words, y, bottom, { left = 72, right = 523, leading = 16, size = 12, indent = 0 } = {}) {
    let isFirst = true;
    for (; y <= bottom && words.length > 0; y += leading) {
        const start = left + (isFirst ? indent : 0);
        const line = [];
        while (words.length > 0 && widthOf([...line, words[0]].join(' '), size) <= right - start) line.push(words.shift());
        page.text(start, y, line.join(' '), { size, wordSpacing: line.length > 1 && words.length > 0 ? (right - start - widthOf(line.join(' '), size)) / (line.length - 1) : 0 });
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
    for (const place of [() => 552, i => (i % 2 ? 36 : 552)]) {
        const { parsed } = await convertPdf(buildPdf(runningPages(4, (page, i) => {
            page.text(place(i), 420, String(i + 1), { size: 9 }).line(place(i) - 4, 425, place(i) + 20, 425);
        }, { length: 1700 })));
        const [text, ...more] = texts(parsed.elements);
        assert.deepEqual(more, []);
        assert.ok(!/\d|_/.test(text));
        assert.ok(parsed.pageNumber);
        assert.ok(!codes(parsed).includes('pdfDrawings'));
    }
});

test('numbers in the margin that don\'t count the pages stay', async () => {
    const paragraphs = await convertPdf(buildPdf(runningPages(3, (page, i) => {
        for (const k of [0, 1, 2]) page.text(40, 154 + k * 160, String(i * 3 + k + 1), { size: 9 });
    })));
    for (let n = 1; n <= 9; n++) assert.ok(paragraphs.content.includes(String(n)));
    const single = await convertPdf(buildPdf(runningPages(1, page => page.text(552, 420, '1', { size: 9 }))));
    assert.ok(single.content.includes('1'));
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
