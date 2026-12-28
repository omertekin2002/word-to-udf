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
