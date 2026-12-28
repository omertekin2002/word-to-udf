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
