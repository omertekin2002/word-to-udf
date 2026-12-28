const { test } = require('node:test');
const assert = require('node:assert/strict');
const { PdfPage, buildPdf, convertPdf, widthOf } = require('./helpers/pdf');

// PDF links: the UDF has none, so the addresses the text doesn't show are listed in a note. A PDF
// holds a link as an area over the page, one for each line it is on.

const [WIDTH, HEIGHT] = [595.28, 841.89];
const PLAIN = 'Dilekçemizin ekindeki belgeler incelenmiş ve karara esas alınmıştır.';

/** The area over some text, as a line of it is given to PdfPage.text */
const areaOf = (x, y, text, size = 12) => [x, HEIGHT - y - 3, x + widthOf(text, size), HEIGHT - y + 10].map(at => at.toFixed(2)).join(' ');
const link = (page, area, address, more = '') => page.annotate(`/Subtype /Link /Rect [${area}] ${more} /A << /S /URI /URI (${address}) >>`);
/** Write a text with a link over it, or over the part `over` of it */
function linked(page, x, y, text, address, over = text) {
    const before = text.slice(0, text.indexOf(over));
    page.text(x, y, text);
    return link(page, areaOf(x + widthOf(before, 12), y, over), address);
}

/** The pdfLinks note of some pages, as [count, [[address, page], ...]], or null */
async function linksOf(...pages) {
    const { parsed } = await convertPdf(buildPdf(pages));
    const note = parsed.findings.find(({ code }) => code === 'pdfLinks');
    return note ? [note.count, Array.from(note.occurrences, ({ example, location }) => [example, location.page])] : null;
}

test('a link whose text is its address isn\'t listed', async () => {
    const shown = [
        ['buro@ornek.av.tr', 'mailto:buro@ornek.av.tr'],
        ['buro@ornek.av.tr', 'mailto:BURO@ornek.av.tr?subject=Dosya'],
        ['E-posta: buro@ornek.av.tr, tel. 0312', 'mailto:buro@ornek.av.tr'],
        ['www.ornek.org', 'https://ornek.org/'],
        ['https://ornek.org/karar', 'https://www.ornek.org/karar/'],
        ['ornek.org/bir karar', 'https://ornek.org/bir%20karar'],
        ['ornek.org/100%25', 'https://ornek.org/100%25'],
        ['(ornek.org/karar)', 'http://ornek.org/karar'],
        ['ornek.org/karar: ilgili karar', 'https://ornek.org/karar'],
        ['Web/E-posta/buro@ornek.av.tr', 'mailto:buro@ornek.av.tr']
    ];
    for (const [text, address] of shown) {
        const page = new PdfPage();
        page.text(72, 80, PLAIN);
        linked(page, 72, 110, text, address);
        assert.equal(await linksOf(page), null, `${text} → ${address}`);
    }
});

test('a link whose text is anything else is listed with its address', async () => {
    const unshown = [
        ['Yargıtay kararı', 'https://ornek.org/karar'],
        ['ornek.org', 'https://ornek.org/karar'],
        ['https://ornek.org/kar...', 'https://ornek.org/karar'],
        ['ornek.org/karar', 'https://ornek.org/'],
        ['https://baskaornek.org', 'https://ornek.org'],
        ['https://ornek.org.tr', 'https://ornek.org'],
        ['https://ornek.org:8080', 'https://ornek.org'],
        ['https://ornek.org/~buro', 'https://ornek.org'],
        ['https://baska.org/ornek.org', 'https://ornek.org'],
        ['https://baska.org/ara?adres=https://ornek.org', 'https://ornek.org'],
        ['kurum@ornek.org', 'https://ornek.org'],
        ['bilgi@ornek.av.tr', 'mailto:buro@ornek.av.tr'],
        ['buro@ornek.av.tr', 'mailto:buro@ornek.av.tr?cc=a@ornek.org']
    ];
    for (const [text, address] of unshown) {
        const page = new PdfPage();
        page.text(72, 80, PLAIN);
        linked(page, 72, 110, text, address);
        assert.deepEqual(await linksOf(page), [1, [[address, 1]]], `${text} → ${address}`);
    }
});

test('the address counts as shown only under the link itself', async () => {
    const page = new PdfPage();
    page.text(72, 80, 'Adres: https://ornek.org/karar');
    linked(page, 72, 110, 'Karar metni ektedir.', 'https://ornek.org/karar', 'Karar metni');
    // Over a place without text
    link(page, '300 300 400 400', 'https://ornek.org/resim');
    assert.deepEqual(await linksOf(page), [2, [['https://ornek.org/karar', 1], ['https://ornek.org/resim', 1]]]);
});

test('a link on a page turned sideways, or set a little askew, is read where its text is', async () => {
    const turned = new PdfPage({ rotate: 90 });
    for (let i = 0; i < 6; i++) turned.text(100 + i * 18, 700, i === 3 ? 'buro@ornek.av.tr' : PLAIN, { angle: 90 });
    const x = 100 + 3 * 18;
    link(turned, `${x - 10} ${HEIGHT - 700} ${x + 3} ${HEIGHT - 700 + widthOf('buro@ornek.av.tr', 12)}`, 'mailto:buro@ornek.av.tr');
    assert.equal(await linksOf(turned), null);

    // The whole page turned by three degrees, the areas around what they are over
    const askew = new PdfPage();
    const [cos, sin] = [Math.cos(Math.PI / 60), Math.sin(Math.PI / 60)];
    for (let i = 0; i < 20; i++) {
        const [left, y, text] = [80 + i * 18 * sin, 150 + i * 18 * cos, i === 7 ? 'buro@ornek.av.tr' : PLAIN];
        askew.text(left, y, text, { angle: 3 });
        const width = widthOf(text, 12);
        if (i === 7) link(askew, `${left} ${HEIGHT - y - 3} ${left + width * cos} ${HEIGHT - y + 10 + width * sin}`, 'mailto:buro@ornek.av.tr');
        if (i === 12) link(askew, `${left} ${HEIGHT - y - 3} ${left + 60} ${HEIGHT - y + 12}`, 'https://ornek.org');
    }
    assert.deepEqual(await linksOf(askew), [1, [['https://ornek.org', 1]]]);
});

test('a link is read by the height of its own letters, not of others on their line', async () => {
    const page = new PdfPage();
    page.text(72, 80, PLAIN);
    // A letterhead: the name in large letters, a small address beside it
    page.text(72, 130, 'AV. AD SOYAD', { size: 26 }).text(300, 130, 'buro@ornek.av.tr', { size: 8 });
    link(page, `300 ${HEIGHT - 132} ${300 + widthOf('buro@ornek.av.tr', 8)} ${HEIGHT - 122}`, 'mailto:buro@ornek.av.tr');
    assert.equal(await linksOf(page), null);
});

test('a page written as a picture shows no address in the text, so its links are listed', async () => {
    const page = new PdfPage();
    // Text at a slant no line can be read along
    for (let i = 0; i < 20; i++) page.text(72, 200 + i * 25, PLAIN, { angle: i % 2 ? 20 : 35 });
    linked(page, 72, 80, 'ornek.org/karar', 'https://ornek.org/karar');
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.ok(parsed.findings.some(({ code }) => code === 'pdfUnreadableText'));
    assert.equal(parsed.findings.find(({ code }) => code === 'pdfLinks').count, 1);
});

test('a link in the header or footer is listed once, and not at all if its text is the address', async () => {
    const pagesWith = (text, address) => Array.from({ length: 4 }, (_, i) => {
        const page = new PdfPage();
        page.paragraph(80, Array.from({ length: 6 }, (_, n) => `${n + 1 + i * 6}. cümle belgenin bu sayfasına aittir ve ötekilerden ayrıdır.`).join(' '));
        return linked(page, 72, 800, text, address);
    });
    assert.equal(await linksOf(...pagesWith('buro@ornek.av.tr', 'mailto:buro@ornek.av.tr')), null);
    assert.deepEqual(await linksOf(...pagesWith('Hukuk Bürosu', 'https://ornek.org')), [1, [['https://ornek.org', 1]]]);
});

test('the same link text and address at different places are links of their own', async () => {
    const page = new PdfPage();
    for (const y of [80, 140, 200]) linked(page, 72, y, 'Karar için bakınız.', 'https://ornek.org/karar', 'bakınız');
    assert.equal((await linksOf(page))[0], 3);
});

/** A paragraph of lines that fill the page, with a link over the part of each that `overs` gives */
function wrapped(lines, overs, address) {
    const page = new PdfPage();
    lines.forEach((text, i) => {
        const y = 80 + i * 18;
        const gap = i < lines.length - 1 ? (WIDTH - 144 - widthOf(text, 12)) / (text.split(' ').length - 1) : 0;
        page.text(72, y, text, { wordSpacing: gap });
        if (!overs[i]) return;
        const at = text.indexOf(overs[i]);
        const [x0, x1] = [text.slice(0, at), text.slice(0, at + overs[i].length)].map(part => 72 + widthOf(part, 12) + gap * (part.split(' ').length - 1));
        link(page, `${x0} ${HEIGHT - y - 3} ${x1} ${HEIGHT - y + 11}`, address);
    });
    return page;
}

test('a link on two lines of a paragraph is one, and its text is that of both', async () => {
    const lines = ['Davalı tarafın dayandığı belge için mahkemenin internet sitesindeki Hukuk Genel',
        'Kurulu kararına bakılmalıdır; karar dosyada da bulunmaktadır.'];
    assert.deepEqual(await linksOf(wrapped(lines, ['Hukuk Genel', 'Kurulu kararına'], 'https://ornek.org/karar')), [1, [['https://ornek.org/karar', 1]]]);
    const long = ['Davalı tarafın dayandığı belgenin adresi şudur: https://ornek.org/kararlar/2024/',
        'hukuk-genel-kurulu dosyada da bulunmaktadır.'];
    assert.equal(await linksOf(wrapped(long, ['https://ornek.org/kararlar/2024/', 'hukuk-genel-kurulu'], 'https://ornek.org/kararlar/2024/hukuk-genel-kurulu')), null);
});

test('two links to one address in a paragraph are two, on one line or on two', async () => {
    const lines = ['Davalı tarafın dayandığı belge için mahkemenin internet sitesindeki birinci karar',
        've aynı yerdeki ikinci karar okunmalıdır; bunlar dosyada da bulunmaktadır.'];
    assert.equal((await linksOf(wrapped(lines, ['birinci karar', 'ikinci karar'], 'https://ornek.org/karar')))[0], 2);
    const page = new PdfPage();
    page.text(72, 80, 'Kararlar: birinci ikinci');
    const x = 72 + widthOf('Kararlar: ', 12);
    link(page, areaOf(x, 80, 'birinci'), 'https://ornek.org/karar');
    link(page, areaOf(x + widthOf('birinci ', 12), 80, 'ikinci'), 'https://ornek.org/karar');
    assert.equal((await linksOf(page))[0], 2);
});

test('a link cut in two by its formatting is one, and so is one area over several lines', async () => {
    const page = new PdfPage();
    page.text(72, 80, 'buro@');
    const x = 72 + widthOf('buro@', 12);
    page.text(x, 80, 'ornek.av.tr', { font: 'B' });
    link(page, areaOf(72, 80, 'buro@'), 'mailto:buro@ornek.av.tr');
    link(page, `${x} ${HEIGHT - 83} ${x + widthOf('ornek.av.tr', 12)} ${HEIGHT - 70}`, 'mailto:buro@ornek.av.tr');
    assert.equal(await linksOf(page), null);

    // The space after a link's text as an area of its own, as Word leaves some
    const spaced = new PdfPage();
    linked(spaced, 72, 80, 'Yargıtay kararı ektedir.', 'https://ornek.org/karar', 'Yargıtay kararı');
    const end = 72 + widthOf('Yargıtay kararı', 12);
    link(spaced, `${end} ${HEIGHT - 83} ${end + 3} ${HEIGHT - 70}`, 'https://ornek.org/karar');
    assert.deepEqual(await linksOf(spaced), [1, [['https://ornek.org/karar', 1]]]);

    // Its quadrilaterals leave out what else is on its lines: here, the address in plain text
    const quads = [[300, 200, 400], [72, 218, 140]].map(([x0, y, x1]) => [x0, y - 10, x1, y - 10, x0, y + 3, x1, y + 3]
        .map((at, i) => (i % 2 ? HEIGHT - at : at)).join(' ')).join(' ');
    const area = new PdfPage();
    area.text(72, 200, 'Adres ornek.org/karar için').text(302, 200, 'Karar metni').text(72, 218, 'okunabilir');
    link(area, `72 ${HEIGHT - 221} 400 ${HEIGHT - 190}`, 'https://ornek.org/karar', `/QuadPoints [${quads}]`);
    assert.deepEqual(await linksOf(area), [1, [['https://ornek.org/karar', 1]]]);
});
