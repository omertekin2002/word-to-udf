const { test } = require('node:test');
const assert = require('node:assert/strict');
const { PdfPage, buildPdf, convertPdf, widthOf } = require('./helpers/pdf');

// Tables of a PDF: which lines and colors make one, what goes into which cell, and tables over pages

const BODY = 'Davaya ilişkin belgeler ekte sunulmuş olup incelenmesi ve değerlendirilmesi saygıyla talep olunur.';
const convert = async pages => (await convertPdf(buildPdf([].concat(pages)))).parsed;
const textOf = ({ runs }) => runs.map(run => (run.type === 'tab' ? '→' : run.type === 'image' ? '[image]' : run.text)).join('');
const codesOf = parsed => Array.from(parsed.findings, ({ code }) => code);
const tablesOf = parsed => Array.from(parsed.elements).filter(({ type }) => type === 'table');
const blocksOf = cell => Array.from(cell.blocks || cell.paragraphs);
const cellText = cell => blocksOf(cell).map(block => (block.type === 'table' ? `<${viewOf(block).join(' / ')}>` : textOf(block))).join('|');
/** A table's rows, each as its cells' texts; ^ goes on from above */
const viewOf = table => Array.from(table.rows, row => Array.from(row.cells, cell => (cell.vMergeContinue ? '^' : cellText(cell)) + (cell.colspan > 1 ? `<${cell.colspan}>` : '')).join(' · '));
/** The edges a cell draws, as letters */
const edgesOf = ({ borders }) => ['top', 'right', 'bottom', 'left'].filter(side => borders[side]).map(side => side[0]).join('');
const outline = parsed => Array.from(parsed.elements, element => (element.type === 'table' ? `<${viewOf(element).join(' / ')}>` : element.type === 'paragraph' ? textOf(element) : element.type))
    .filter(text => text !== '');

const XS = [72, 122, 372, 522];
const YS = [120, 138, 156, 174];
const ROWS = [['Sıra', 'Açıklama', 'Tutar'], ['1', 'Kira alacağı', '12.500,00'], ['2', 'Aidat borcu', '1.250,00']];
const VIEW = ['Sıra · Açıklama · Tutar', '1 · Kira alacağı · 12.500,00', '2 · Aidat borcu · 1.250,00'];

/** A page with a paragraph over and under the place of a table */
function page({ after = 400 } = {}) {
    const result = new PdfPage();
    result.paragraph(80, BODY);
    if (after) result.paragraph(after, BODY);
    return result;
}

/** The texts of a table's cells, without its lines */
function write(target, xs = XS, ys = YS, rows = ROWS) {
    rows.forEach((cells, i) => cells.forEach((text, j) => text && target.text(xs[j] + 5, ys[i] + 13, text)));
    return target;
}

const across = (target, ys = YS, [from, to] = [72, 522]) => ys.reduce((own, y) => own.line(from, y, to, y), target);
const down = (target, xs = XS, [from, to] = [120, 174]) => xs.reduce((own, x) => own.line(x, from, x, to), target);

// ---- Which lines make a table ----------------------------------------------------------------

test('a table without lines at its sides keeps its outer columns, and only the edges drawn', async () => {
    for (const isJoined of [true, false]) {
        const target = down(write(page()), XS.slice(1, 3));
        // Drawn whole, or cell by cell
        if (isJoined) across(target);
        else for (const y of YS) for (let i = 0; i < 3; i++) target.line(XS[i], y, XS[i + 1], y);
        const [table, ...others] = tablesOf(await convert(target));
        assert.equal(others.length, 0);
        assert.deepEqual(viewOf(table), VIEW);
        assert.deepEqual(Array.from(table.rows[1].cells, edgesOf), ['trb', 'trbl', 'tbl']);
    }
});

test('lines only across, only down, only around, and only between cells make a table', async () => {
    const cases = [
        [across(write(page())), ['tb', 'tb', 'tb']],
        [down(write(page()), XS.slice(1, 3)), ['r', 'rl', 'l']],
        [down(across(write(page()), [YS[0], YS[3]]), [XS[0], XS[3]]), ['l', '', 'r']],
        [down(across(write(page()), YS.slice(1, 3)), XS.slice(1, 3)), ['trb', 'trbl', 'tbl']]
    ];
    for (const [target, edges] of cases) {
        const [table] = tablesOf(await convert(target));
        assert.deepEqual(viewOf(table), VIEW);
        assert.deepEqual(Array.from(table.rows[1].cells, edgesOf), edges);
    }
});

test('the lines of a cell stay in it where a table has lines only across', async () => {
    const target = across(page(), [120, 154, 188]);
    [['1', 'Birinci yıla ait kira', 'Banka hesap dökümü'], ['2', 'İkinci yıla ait kira', 'Yönetim yazısı ile']].forEach((row, i) => {
        write(target, XS, [120 + i * 34], [row]);
        write(target, XS, [134 + i * 34], [['', 'bedeli ödenmemiştir', 'sabittir']]);
    });
    const [table] = tablesOf(await convert(target));
    assert.equal(table.rows.length, 2);
    assert.match(viewOf(table)[0], /^1 · Birinci yıla ait kira.bedeli ödenmemiştir · Banka hesap dökümü.sabittir$/);
});

test('labels with their values, prose between two rules and text at tabs are no table', async () => {
    const labels = down(across(page(), [120, 174]), [72, 522]);
    write(labels, [72, 172], YS, [['DAVACI :', 'Ad Soyad'], ['VEKİLİ :', 'Av. Başka İsim'], ['KONU :', 'Alacak']]);
    const [box] = tablesOf(await convert(labels));
    assert.equal(box.columnWidths.length, 1);
    const plain = await convert(write(page()));
    assert.equal(tablesOf(plain).length, 0);
    const ruled = page({ after: null }).line(72, 150, 522, 150).line(72, 300, 522, 300).line(72, 450, 522, 450);
    ruled.paragraph(170, BODY);
    ruled.paragraph(320, BODY);
    assert.equal(tablesOf(await convert(ruled)).length, 0);
});

test('a heading and a total without lines of their own are rows of the table under and over them', async () => {
    const target = write(page()).table(XS, YS.slice(1), []);
    write(target, XS, [174], [['', 'Genel toplam', '13.750,00']]);
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), [...VIEW, ' · Genel toplam · 13.750,00']);
    // A signature under a table isn't
    const signed = page().table(XS, YS, ROWS).text(300, 200, 'Davacı Vekili');
    assert.equal(tablesOf(await convert(signed))[0].rows.length, 3);
});

/** Dashes or dots along a line, each as an area of its own */
function pieces(target, [x0, y0, x1, y1], { length, gap, thickness }) {
    const isAcross = y0 === y1;
    for (let at = isAcross ? x0 : y0; at < (isAcross ? x1 : y1); at += length + gap) {
        if (isAcross) target.fill(at, y0, at + length, y0 + thickness, '0 0 0');
        else target.fill(x0, at, x0 + thickness, at + length, '0 0 0');
    }
}

test('borders of dashes and dots are lines with a style, and underline nothing', async () => {
    const cases = [[{ length: 2.25, gap: 1.5, thickness: 0.75 }, 'dashed'], [{ length: 0.5, gap: 0.5, thickness: 0.5 }, 'dotted'], [{ length: 0.75, gap: 0.75, thickness: 0.75 }, 'dotted']];
    for (const [piece, style] of cases) {
        const target = write(page());
        for (const y of YS) pieces(target, [72, y, 522, y], piece);
        for (const x of XS) pieces(target, [x, 120, x, 174], piece);
        const [table] = tablesOf(await convert(target));
        assert.deepEqual(viewOf(table), VIEW);
        assert.equal(table.rows[1].cells[1].borders.top.val, style);
        assert.ok(!table.rows.some(row => row.cells.some(cell => cell.paragraphs.some(({ runs }) => runs.some(run => run.underline)))));
    }
    const stroked = page().raw('[3 2] 0 d').table(XS, YS, ROWS).raw('[] 0 d');
    assert.equal(tablesOf(await convert(stroked))[0].rows[0].cells[0].borders.top.val, 'dashed');
});

test('borders drawn as thick areas make a table, not pictures', async () => {
    const target = write(page(), XS, [120, 144, 168, 192]);
    for (const y of [120, 144, 168, 192]) target.fill(70, y - 2.25, 524, y + 2.25, '0 0 0');
    for (const x of XS) target.fill(x - 2.25, 118, x + 2.25, 194, '0 0 0');
    const parsed = await convert(target);
    assert.deepEqual(viewOf(tablesOf(parsed)[0]), VIEW);
    assert.equal(tablesOf(parsed)[0].rows[0].cells[0].borders.top.size, 36);
    assert.ok(!outline(parsed).join().includes('[image]'));
});

test('double lines are one border, also with the outer line a frame of its own', async () => {
    const target = page();
    for (const y of [120, 160, 200]) target.line(70, y - 1.9, 524, y - 1.9).line(70, y + 1.9, 524, y + 1.9);
    for (const x of [72, 297, 522]) target.line(x - 1.9, 118, x - 1.9, 202).line(x + 1.9, 118, x + 1.9, 202);
    write(target, [72, 297], [125, 165], [['Belge no', 'A1'], ['Tarih', '01.01.2026']]);
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), ['Belge no · A1', 'Tarih · 01.01.2026']);
    assert.equal(table.rows[0].cells[0].borders.bottom.val, 'double');

    const framed = page();
    for (const [x0, y0, x1, y1] of [[70, 118, 524, 176], [73, 121, 121, 137], [124, 121, 521, 137], [73, 140, 121, 173], [124, 140, 521, 173]]) {
        framed.line(x0, y0, x1, y0).line(x0, y1, x1, y1).line(x0, y0, x0, y1).line(x1, y0, x1, y1);
    }
    write(framed, [73, 124], [121, 140], [['a', 'b'], ['c', 'd']]);
    assert.deepEqual(viewOf(tablesOf(await convert(framed))[0]), ['a · b', 'c · d']);
});

test('cells drawn apart from each other are one table', async () => {
    for (const gap of [3, 8]) {
        const target = page();
        ROWS.forEach((row, i) => row.forEach((text, j) => {
            const [x0, x1, y0] = [[72, 122, 372][j] + gap, [122, 372, 522][j], 120 + i * (20 + gap)];
            target.line(x0, y0, x1, y0).line(x0, y0 + 20, x1, y0 + 20).line(x0, y0, x0, y0 + 20).line(x1, y0, x1, y0 + 20).text(x0 + 5, y0 + 14, text);
        }));
        const tables = tablesOf(await convert(target));
        assert.equal(tables.length, 1);
        assert.deepEqual(viewOf(tables[0]), VIEW);
    }
});

test('boxes side by side stay side by side', async () => {
    const target = page();
    ['Hazırlayan', 'Kontrol eden', 'Onaylayan'].forEach((text, i) => target.table([72 + i * 160, 200 + i * 160], [120, 180], [[text]]));
    const tables = tablesOf(await convert(target));
    assert.equal(tables.length, 1);
    assert.deepEqual(viewOf(tables[0]), ['Hazırlayan ·  · Kontrol eden ·  · Onaylayan']);
    assert.equal(edgesOf(tables[0].rows[0].cells[1]), 'rl');
});

test('cells that only their color shows make a table with those colors', async () => {
    const grid = page();
    ROWS.forEach((row, i) => row.forEach((text, j) => grid.fill(XS[j], YS[i], XS[j + 1], YS[i + 1], i === 0 ? '0.2 0.4 0.8' : '0.8 0.85 0.9')));
    const [table] = tablesOf(await convert(write(grid)));
    assert.deepEqual(viewOf(table), VIEW);
    assert.equal(table.rows[0].cells[2].bgColor, '#3366CC');
    // Every other row, all across
    const striped = page().fill(72, 120, 522, 138, '0.8 0.85 0.9').fill(72, 156, 522, 174, '0.8 0.85 0.9');
    const [bands] = tablesOf(await convert(write(striped)));
    assert.deepEqual(viewOf(bands), VIEW);
    assert.deepEqual(Array.from(bands.rows, row => Boolean(row.cells[1].bgColor)), [true, false, true]);
    // The cells of the rows in between colored, with lines over and under the heading and at the foot
    const ruled = page();
    for (const y of [138, 174]) XS.slice(1).forEach((x, i) => ruled.fill(XS[i], y, x, y + 18, '0.8 0.85 0.9'));
    across(write(ruled, XS, [...YS, 192], [...ROWS, ['3', 'Yakıt gideri', '750,00']]), [120, 138, 192]);
    const [light] = tablesOf(await convert(ruled));
    assert.deepEqual(viewOf(light), [...VIEW, '3 · Yakıt gideri · 750,00']);
    assert.deepEqual(Array.from(light.rows, row => edgesOf(row.cells[1])), ['tb', 't', '', 'b']);
});

test('an underline or a strike-through next to a cell\'s line stays the text\'s', async () => {
    const target = page().table([72, 172, 272], [120, 137, 154], [['Altı çizili', 'Tam'], ['silinen', 'düz']]);
    target.line(77, 135, 77 + 11 * 6 - 3, 135, 0.6).line(174.5, 135.5, 269, 135.5, 0.6).line(77, 148.5, 77 + 7 * 6, 148.5, 0.6);
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), ['Altı çizili · Tam', 'silinen · düz']);
    const run = (row, column) => table.rows[row].cells[column].paragraphs[0].runs[0];
    assert.ok(run(0, 0).underline && run(0, 1).underline && run(1, 0).strike && !run(1, 1).underline);
});

test('a merged cell keeps the table\'s outer border on all its rows', async () => {
    const target = page();
    for (const y of [120, 192]) target.line(72, y, 522, y);
    for (const y of [138, 156, 174]) target.line(72, y, 372, y);
    down(target, XS.slice(0, 3), [120, 192]);
    // Drawn row by row, though the cell has no lines in it
    for (const y of [120, 138, 156, 174]) target.line(522, y + 0.5, 522, y + 17.5);
    write(target, XS, [120, 138, 156, 174], [['Ad', 'Soyad', 'Fotoğraf'], ['Baro', 'Ankara'], ['Sicil', '12345'], ['Tarih', '2026']]);
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(Array.from(table.rows, row => row.cells[2].borders.right && row.cells[2].borders.right.val), ['single', 'single', 'single', 'single']);
});

test('tables in a cell or a frame are written in it, between its text', async () => {
    const target = page().table([72, 172, 522], [120, 220, 240], [['Dış sol', 'Üst metin'], ['Alt sol', 'Alt sağ']]);
    target.table([180, 260, 340], [142, 160, 178], [['iç 1', 'iç 2'], ['iç 3', 'iç 4']]).text(177, 200, 'Alt metin');
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), ['Dış sol · Üst metin|<iç 1 · iç 2 / iç 3 · iç 4>|Alt metin', 'Alt sol · Alt sağ']);
    assert.ok(!blocksOf(table.rows[0].cells[1])[0].runs[0].underline);
    const { xml } = await convertPdf(buildPdf([target]));
    assert.equal((xml.match(/<table /g) || []).length, 2);
});

test('a label before a row of boxes goes into the table with them', async () => {
    const target = page().table([150, 168, 186, 204, 222], [120, 140], [['1', '2', '3', '4']]).text(72, 134, 'TC Kimlik:');
    const parsed = await convert(target);
    assert.deepEqual(outline(parsed).slice(1, -1), ['<TC Kimlik: · 1 · 2 · 3 · 4>']);
    assert.equal(edgesOf(tablesOf(parsed)[0].rows[0].cells[0]), 'r');
});

// ---- What is in the cells --------------------------------------------------------------------

test('a text wider than its cell stays whole in the cell it starts in', async () => {
    const [lost] = tablesOf(await convert(page().table([72, 172, 272], [120, 138, 156], [['Ad', 'E-posta'], ['Kişi', 'ornek.kisi@ornekhukuk.example']])));
    assert.equal(viewOf(lost)[1], 'Kişi · ornek.kisi@ornekhukuk.example');
    const [mixed] = tablesOf(await convert(page().table([72, 172, 272], [120, 138, 156], [['Hesap', 'Tutar'], ['TR000000000000000000', '4.500,00']])));
    assert.equal(viewOf(mixed)[1], 'TR000000000000000000 · 4.500,00');
    // Numbers set to the right run out to the left
    const wide = page().table([72, 172, 222, 322], [120, 138, 156], [['Kalem', 'Tutar', 'Not'], ['a', '', 'b']]).text(218 - 11 * 6, 151, '1234.567,89');
    assert.equal(viewOf(tablesOf(await convert(wide))[0])[1], 'a · 1234.567,89 · b');
});

test('text over a table\'s text is kept in the cell and beside the table', async () => {
    const target = page().table([72, 172, 272], [120, 138, 156], [['Ad', 'Soyad'], ['Baro', 'Ankara']]);
    // One line of a stamp, partly over a cell's text and partly beside the table
    target.text(180, 131, 'KAYITLI', { color: '1 0 0' }).text(300, 131, 'EVRAK', { color: '1 0 0' });
    const parsed = await convert(target);
    const all = outline(parsed).join('\n');
    for (const text of ['Soyad', 'Ankara', 'KAYITLI', 'EVRAK']) assert.equal(all.split(text).length, 2, `${text} in\n${all}`);
    const [table] = tablesOf(parsed);
    assert.match(cellText(table.rows[0].cells[1]), /KAYITLI/);
    assert.ok(!viewOf(table).join().includes('EVRAK'));
});

test('text turned to run up or down in a cell is written across, with a note', async () => {
    const target = page().table([72, 100, 522], [120, 220, 320], [['', 'Ad Soyad'], ['', 'Başka İsim']]);
    target.text(90, 210, 'DAVACI TARAF', { angle: 90 }).text(82, 232, 'DAVALI TARAF', { angle: -90 }).text(560, 500, 'Kenar yazısı', { angle: 90 });
    const parsed = await convert(target);
    assert.deepEqual(viewOf(tablesOf(parsed)[0]), ['DAVACI TARAF · Ad Soyad', 'DAVALI TARAF · Başka İsim']);
    const finding = code => parsed.findings.find(own => own.code === code);
    assert.equal(finding('pdfVerticalText').count, 2);
    assert.equal(finding('pdfRotatedText').count, 1);
});

test('pictures and text keep their order in a cell', async () => {
    const target = page({ after: 600 }).table([72, 297, 522], [120, 330], [['Birinci başlık', '']]);
    target.image(80, 140, 160, 190).text(77, 215, 'İkinci başlık').image(80, 225, 160, 275).text(77, 300, 'Son satır');
    target.image(305, 125, 385, 175).text(302, 195, 'Resmin altındaki yazı');
    const [table] = tablesOf(await convert(target));
    const [first, second] = table.rows[0].cells.map(cell => cellText(cell).replace(/\|+/g, '|'));
    assert.equal(first, 'Birinci başlık|[image]|İkinci başlık|[image]|Son satır');
    assert.equal(second, '[image]|Resmin altındaki yazı');
    assert.equal(table.rows[0].cells[1].vAlign, 'top');
});

test('empty lines and space between a cell\'s paragraphs are kept', async () => {
    const target = page().table([72, 297, 522], [120, 260], [['DAVACI', 'Birinci satır']]);
    target.text(77, 135 + 13.8 * 3, 'Ad Soyad').text(77, 135 + 13.8 * 4, 'İmza').text(302, 135 + 13.8, 'İkinci satır').text(302, 135 + 13.8 * 2 + 9, 'Aralıklı paragraf');
    const [table] = tablesOf(await convert(target));
    const [first, second] = table.rows[0].cells;
    assert.equal(cellText(first), 'DAVACI|||Ad Soyad|İmza');
    const last = blocksOf(second).pop();
    assert.equal(textOf(last), 'Aralıklı paragraf');
    assert.ok(Math.abs(last.spaceBefore - 9) <= 1, String(last.spaceBefore));
});

test('a highlight in a cell stays on its words; a cell\'s color is the cell\'s, in strips too', async () => {
    const target = page().table([72, 297, 522], [120, 150, 180], []).fill(77, 124, 77 + 42, 138, '1 1 0').text(77, 135, 'vurgulu söz');
    for (let y = 120; y < 150; y += 10) target.fill(297, y, 522, y + 10, '1 0.9 0.6');
    target.text(302, 135, 'Şeritli hücre').fill(72, 150, 297, 180, '0.8 1 0.8').text(77, 165, 'Renkli hücre');
    const [table] = tablesOf(await convert(target));
    const cell = (row, column) => table.rows[row].cells[column];
    assert.equal(cell(0, 0).bgColor, null);
    assert.deepEqual(Array.from(cell(0, 0).paragraphs[0].runs, ({ text, background }) => [text, background || null]), [['vurgulu', '#FFFF00'], [' söz', null]]);
    assert.equal(cell(0, 1).bgColor, '#FFE699');
    assert.equal(cell(1, 0).bgColor, '#CCFFCC');
    assert.ok(!cell(1, 0).paragraphs[0].runs[0].background);
});

test('texts that end or center on each other in a column are aligned so, whatever the padding', async () => {
    const target = page().table([72, 297, 522], [120, 140, 160, 180], []);
    ['12.500,00', '1.250,00', '750,00'].forEach((text, i) => target.right(510, 134 + i * 20, text));
    ['Uzunca metin', 'Kısa', 'x'].forEach((text, i) => target.text(150 - text.replace(/ /g, '').length * 3 - (text.length - text.replace(/ /g, '').length) * 1.5, 134 + i * 20, text));
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(Array.from(table.rows, row => row.cells[1].paragraphs[0].alignment), ['right', 'right', 'right']);
    assert.deepEqual(Array.from(table.rows, row => row.cells[0].paragraphs[0].alignment), ['center', 'center', 'center']);
    assert.ok(table.rows.every(row => !row.cells[1].paragraphs[0].leftIndent));
});

test('justified text in a cell with wide padding has spaces, not tabs', async () => {
    const target = page({ after: 500 }).table([72, 172, 522], [120, 260], [['Açıklama']]);
    target.paragraph(135, `${BODY} ${BODY} ${BODY}`, { left: 177, right: 500, justify: true, leading: 14 });
    const [table] = tablesOf(await convert(target));
    const [paragraph, ...others] = table.rows[0].cells[1].paragraphs;
    assert.equal(others.length, 0);
    assert.equal(textOf(paragraph), `${BODY} ${BODY} ${BODY}`);
    assert.equal(paragraph.alignment, 'justify');
    assert.ok(paragraph.rightIndent > 5);
    // Lines that only happen to be broken in a narrow cell aren't justified
    const plain = page().table([72, 172, 522], [120, 160], [['Kısa metin']]).text(77, 149, 'iki satır');
    assert.equal(tablesOf(await convert(plain))[0].rows[0].cells[0].paragraphs[0].alignment, 'left');
});

test('bullets drawn as small shapes are written as characters', async () => {
    const dot = (target, x, y, r) => target.raw(`0 0 0 rg ${x + r} ${target.height - y} m ${x + r} ${target.height - y + r * 0.55} ${x + r * 0.55} ${target.height - y + r} ${x} ${target.height - y + r} c ` +
        `${x - r * 0.55} ${target.height - y + r} ${x - r} ${target.height - y + r * 0.55} ${x - r} ${target.height - y} c ${x - r} ${target.height - y - r * 0.55} ${x - r * 0.55} ${target.height - y - r} ${x} ${target.height - y - r} c ` +
        `${x + r * 0.55} ${target.height - y - r} ${x + r} ${target.height - y - r * 0.55} ${x + r} ${target.height - y} c f`);
    const target = page().table([72, 172, 522], [120, 170], [['Talepler']]);
    ['Tahliye kararı', 'Alacağın tahsili'].forEach((text, i) => dot(target, 184, 131 + i * 16, 2).text(194, 135 + i * 16, text));
    const [table] = tablesOf(await convert(target));
    assert.equal(cellText(table.rows[0].cells[1]), '•→Tahliye kararı|•→Alacağın tahsili');
});

// ---- Tables over several pages ---------------------------------------------------------------

/** Rows of a table on a page, from a height down to its foot */
function sheet(rows, { xs = XS, y = 80, height = 18, isOpen = {} } = {}) {
    const target = new PdfPage();
    const ys = Array.from({ length: rows.length + 1 }, (_, i) => y + i * height);
    const own = ys.filter((_, i) => !(isOpen.top && i === 0) && !(isOpen.foot && i === rows.length));
    own.forEach(at => target.line(xs[0], at, xs[xs.length - 1], at));
    xs.forEach(x => target.line(x, y, x, ys[rows.length]));
    return write(target, xs, ys, rows);
}

const items = (from, count) => Array.from({ length: count }, (_, i) => [String(from + i), `Kalem ${from + i}`, `${from + i}00,00`]);

test('a heading of two rows repeated on the next page is written once, both rows as headings', async () => {
    const heading = [['ALACAK', 'KALEMLERİ', 'TABLOSU'], ['Sıra', 'Açıklama', 'Tutar']];
    const [table, ...others] = tablesOf(await convert([sheet([...heading, ...items(1, 37)]), sheet([...heading, ...items(38, 4)])]));
    assert.equal(others.length, 0);
    assert.equal(table.rows.length, 43);
    assert.deepEqual(Array.from(table.rows.slice(0, 3), row => Boolean(row.header)), [true, true, false]);
    // A row of data that happens to be the same isn't a heading
    const [same] = tablesOf(await convert([sheet([['Sıra', 'Açıklama', 'Tutar'], ['1', 'Kira', '100'], ...items(2, 37)]), sheet([['Sıra', 'Açıklama', 'Tutar'], ['1', 'Kira', '100'], ...items(50, 4)])]));
    assert.equal(same.rows.length, 44);
    assert.equal(viewOf(same).filter(row => row === '1 · Kira · 100').length, 2);
});

test('rows at a page\'s end without a line there stay in the table', async () => {
    const [table, ...others] = tablesOf(await convert([sheet(items(1, 39), { isOpen: { foot: true } }), sheet(items(40, 5), { isOpen: { top: true } })]));
    assert.equal(others.length, 0);
    assert.deepEqual(viewOf(table), items(1, 44).map(row => row.join(' · ')));
});

test('a row that goes on over the page is one row, its sentence whole', async () => {
    const long = 'Bu cümle uzun bir hücre metninin parçasıdır ve sayfanın sonunda bitmez çünkü devamı sonraki sayfadadır.';
    const text = Array.from({ length: 40 }, () => long).join(' ');
    // Set the text in lines, and break the page after some of them
    const lines = [];
    for (const word of text.split(' ')) {
        const last = lines[lines.length - 1];
        const width = value => Array.from(value).reduce((sum, char) => sum + (char === ' ' ? 3 : 6), 0);
        if (last && width(`${last} ${word}`) <= 390) lines[lines.length - 1] += ` ${word}`;
        else lines.push(word);
    }
    const first = new PdfPage().table([72, 122, 522], [60, 780], [['1']]);
    lines.slice(0, 51).forEach((line, i) => first.text(127, 75 + i * 13.8, line));
    const second = new PdfPage().table([72, 122, 522], [60, 60 + (lines.length - 51) * 13.8 + 8, 60 + (lines.length - 51) * 13.8 + 28], [[], ['2', 'Son satır']]);
    lines.slice(51).forEach((line, i) => second.text(127, 75 + i * 13.8, line));
    assert.ok(lines.length > 52);
    const [table] = tablesOf(await convert([first, second]));
    assert.deepEqual(viewOf(table), [`1 · ${text}`, '2 · Son satır']);
});

test('a page whose rows have another split of columns goes on with the same table', async () => {
    const heading = ['Sıra', 'Açıklama', 'Tutar'];
    const next = sheet([heading, ...items(39, 3)]);
    next.line(447, 98, 447, 116).text(452, 111, 'ek');
    const [table, ...others] = tablesOf(await convert([sheet([heading, ...items(1, 38)]), next]));
    assert.equal(others.length, 0);
    assert.equal(table.rows.length, 42);
    assert.equal(table.columnWidths.length, 4);
    assert.equal(viewOf(table)[1], '1 · Kalem 1 · 100,00<2>');
    assert.equal(viewOf(table)[39], '39 · Kalem 39 · 3900,00 · ek');
});

// ---- Tables beside text, and columns ---------------------------------------------------------

test('a table in one column leaves the other column whole', async () => {
    const target = new PdfPage();
    const sentence = (name, from, count) => Array.from({ length: count }, (_, i) => `${name} sütunun ${from + i}. cümlesi burada yer alır ve sürer.`).join(' ');
    const [left, right, after] = [sentence('Sol', 1, 12), sentence('Sağ', 1, 24), sentence('Son', 1, 5)];
    const top = target.paragraph(80, left, { left: 72, right: 287, leading: 14 });
    target.table([72, 180, 287], [top, top + 18, top + 36], [['Kira', '900'], ['Aidat', '120']]);
    target.paragraph(top + 60, after, { left: 72, right: 287, leading: 14 });
    target.paragraph(80, right, { left: 308, right: 523, leading: 14 });
    assert.deepEqual(outline(await convert(target)), [left, '<Kira · 900 / Aidat · 120>', after, right]);
});

test('a paragraph beside a table stays whole', async () => {
    const target = page().table([72, 172, 272], [120, 138, 156, 174], [['Tutar', '900'], ['Faiz', '90'], ['Masraf', '45']]);
    const text = 'Tablonun yanında akan bu paragraf birkaç satır sürmekte ve tablonun alt kenarından sonra da devam etmektedir çünkü uzundur ve bölünmez.';
    const words = text.split(' ');
    const lines = [];
    for (const word of words) {
        const last = lines[lines.length - 1];
        const width = value => Array.from(value).reduce((sum, char) => sum + (char === ' ' ? 3 : 6), 0);
        if (last && last.left + width(`${last.text} ${word}`) <= 523) last.text += ` ${word}`;
        else lines.push({ left: lines.length < 4 ? 282 : 72, text: word });
    }
    lines.forEach((line, i) => target.text(line.left, 130 + i * 14, line.text));
    const parsed = await convert(target);
    assert.ok(outline(parsed).includes(text), outline(parsed).join('\n'));
    assert.ok(outline(parsed).includes('<Tutar · 900 / Faiz · 90 / Masraf · 45>'));
    assert.ok(codesOf(parsed).includes('pdfTables'));
});

test('a paragraph goes on from one column to the next, and the last page keeps the columns', async () => {
    // Lines that end at one edge, as all but a paragraph's last do
    const full = i => `tam satır metni ${String(100 + i)} aynen sürer böyleceve`;
    const target = new PdfPage();
    const last = new PdfPage();
    const put = (page, x, y, i) => page.text(x, y, full(i));
    for (let i = 0; i < 50; i++) put(target, 72, 80 + i * 14, i);
    for (let i = 0; i < 50; i++) put(target, 330, 80 + i * 14, 50 + i);
    for (let i = 0; i < 6; i++) put(last, 72, 80 + i * 14, 100 + i);
    last.text(72, 80 + 6 * 14, 'son satır burada biter.');
    const text = [...Array.from({ length: 106 }, (_, i) => full(i)), 'son satır burada biter.'].join(' ');
    assert.deepEqual(outline(await convert([target, last])), [text]);
});

// ---- Rows that aren't a repeated heading, and lines that are rows ----------------------------

/** Two pages, each filled by a table whose rows are `texts(page, row)` */
const sheets = (xs, texts, { count = 38, step = 18, draw = () => {} } = {}) => [0, 1].map(k => {
    const target = new PdfPage();
    const ys = Array.from({ length: count + 1 }, (_, i) => 72 + i * step);
    target.table(xs, ys, Array.from({ length: count }, (_, i) => texts(k, i)));
    draw(target, ys, k);
    return target;
});

test('rows of photos over two pages all stay, with the same captions too', async () => {
    const photos = caption => sheets([72, 297, 522], () => [], {
        count: 3, step: 228, draw: (target, ys, k) => ys.slice(0, 3).forEach((y, i) => [82, 307].forEach((x, j) => {
            target.picture(x, y + 10, x + 200, y + 200, { columns: 4, rows: 4, gray: () => 10 + k * 60 + i * 20 + j * 7 });
            if (caption) target.text(x, y + 218, caption);
        }))
    });
    for (const caption of ['', 'Olay yeri']) {
        const { parsed } = await convertPdf(buildPdf(photos(caption)), { drawAs: number => ['AAAA', 'BBBB'][number - 1] });
        const texts = tablesOf(parsed).flatMap(viewOf);
        assert.equal(texts.length, 6, caption);
        assert.equal(texts.join().split('[image]').length - 1, 12, caption);
    }
});

test('a row of data that is the same on both pages is kept under a repeated heading', async () => {
    for (const font of ['B', 'T']) {
        const pages = sheets([72, 297, 522], (k, i) => (i === 0 ? [] : i === 1 ? ['Davacı', 'Kabul'] : [`Kişi ${k * 40 + i}`, 'Red']),
            { draw: target => target.text(77, 87, 'Taraf', { font }).text(302, 87, 'Durum', { font }) });
        const [table] = tablesOf(await convert(pages));
        const view = viewOf(table);
        assert.equal(view.filter(row => row === 'Taraf · Durum').length, 1);
        assert.equal(view.filter(row => row === 'Davacı · Kabul').length, 2);
        assert.equal(table.rows.length, 75);
    }
});

test('narrow columns of numbers over two pages keep their rows apart', async () => {
    const [table] = tablesOf(await convert(sheets([72, 102, 150], (k, i) => [`${2000 + k * 38 + i}`, `${100000 + (k * 38 + i) * 7}`])));
    assert.equal(table.rows.length, 76);
    assert.equal(viewOf(table)[38], '2038 · 100266');
});

test('a row with an empty cell after a page break without a line is a row of its own', async () => {
    const xs = [72, 122, 372, 522];
    const pages = [0, 1].map(k => {
        const target = new PdfPage();
        const ys = Array.from({ length: 39 }, (_, i) => 72 + i * 18);
        across(target, k === 0 ? ys.slice(0, -1) : ys.slice(1));
        down(target, xs, [72, ys[38]]);
        return write(target, xs, ys, Array.from({ length: 38 }, (_, i) => [`${k * 38 + i + 1}`, `Kalem ${k * 38 + i + 1}`, k === 1 && i === 0 ? '' : '7,00']));
    });
    const [table] = tablesOf(await convert(pages));
    assert.equal(table.rows.length, 76);
    assert.equal(viewOf(table)[38], '39 · Kalem 39 · ');
});

test('text beside two tables at different heights is written once', async () => {
    const target = page();
    target.table([200, 270, 340], [120, 160, 200, 240, 280], [['a', 'b'], ['c', 'd'], ['e', 'f'], ['g', 'h']]);
    target.table([400, 460, 522], [180, 200, 220], [['x', 'y'], ['z', 'w']]).text(72, 265, 'Sol etiket');
    assert.equal(outline(await convert(target)).join('\n').split('Sol etiket').length, 2);
});

test('names for signatures right under a table are no row of it', async () => {
    const target = page().table([72, 297, 522], [120, 138, 156], [['Tarih', 'Yer'], ['01.01.2026', 'Ankara']]);
    target.text(77, 172, 'Davacı').text(302, 172, 'Davalı').text(77, 186, 'Ad Soyad').text(302, 186, 'Unvan');
    const parsed = await convert(target);
    assert.deepEqual(viewOf(tablesOf(parsed)[0]), ['Tarih · Yer', '01.01.2026 · Ankara']);
    assert.match(outline(parsed).join('\n'), /Davacı→Davalı[\s\S]*Ad Soyad→Unvan/);
});

test('rows without lines between them are parted under a ruled heading, and down a whole page', async () => {
    const rows = [ROWS[0], ...Array.from({ length: 8 }, (_, i) => [`${i + 1}`, `Kalem ${i + 1}`, i === 2 ? '' : `${i * 7},00`])];
    const ys = rows.map((_, i) => 120 + i * 18);
    const framed = down(across(write(page(), XS, ys, rows), [120, 138, 282]), [72, 522], [120, 282]);
    assert.deepEqual(viewOf(tablesOf(await convert(framed))[0]), rows.map(row => row.join(' · ')));

    const long = Array.from({ length: 38 }, (_, i) => [`${i + 1}`, `Kalem ${i + 1}`, `${i * 7},00`]);
    const sheetYs = long.map((_, i) => 72 + i * 18);
    const [table] = tablesOf(await convert(down(write(new PdfPage(), XS, sheetYs, long), XS, [72, 756])));
    assert.deepEqual(viewOf(table), long.map(row => row.join(' · ')));
});

test('a heading that stands over none of its column\'s values is still that column\'s', async () => {
    const amounts = ['12.500,00', '1.250,00', '48.000,00', '950,00'];
    const rows = [['Sıra', 'Kalem', 'Tutar'], ...amounts.map((amount, i) => [String(i + 1), ['Kira alacağı', 'Aidat borcu'][i % 2], amount])];
    const ys = [120, 138, 156, 174, 192, 210];
    const layout = () => rows.reduce((own, [number, item, amount], i) => {
        own.text(77, ys[i] + 13, number).text(127, ys[i] + 13, item);
        return i === 0 ? own.text(377, ys[i] + 13, amount) : own.right(517, ys[i] + 13, amount);
    }, page());
    // Lines under every row; over and under the heading and at the end; only around
    for (const target of [across(layout(), ys), across(layout(), [120, 138, 210]), down(across(layout(), [120, 210]), [72, 522], [120, 210])]) {
        const [table, ...others] = tablesOf(await convert(target));
        assert.equal(others.length, 0);
        assert.deepEqual(viewOf(table), rows.map(row => row.join(' · ')));
    }
});

test('an amount broken in its narrow column stays in one row', async () => {
    const ys = [120, 140, 176, 196];
    const target = across(page(), ys);
    [['Sıra', 'Kalem', 'Tutar'], ['1', 'Posta gideri (10', '90.603,2']].forEach(([number, item, amount], i) => target.text(77, ys[i] + 13, number).text(127, ys[i] + 13, item).right(517, ys[i] + 13, amount));
    target.text(127, 168, 'Eylül 2017)').right(517, 168, '2 TL');
    target.text(77, 189, '2').text(127, 189, 'Aidat').right(517, 189, '10.207,64');
    const [table] = tablesOf(await convert(target));
    assert.equal(table.rows.length, 3);
    assert.equal(viewOf(table)[1], '1 · Posta gideri (10|Eylül 2017) · 90.603,22 TL');
});

test('the word before a total that stands under no other text is in the column beside it', async () => {
    const amounts = ['813,69', '40.031,30', '20.060,30'];
    const rows = [['Sıra', 'Kalem', 'Tutar'], ...amounts.map((amount, i) => [String(i + 1), ['Hafta tatili', 'Kira farkı'][i % 2], amount])];
    const ys = [120, 138, 156, 174, 192, 210];
    const target = across(page(), ys);
    rows.forEach(([number, item, amount], i) => target.text(77, ys[i] + 13, number).text(127, ys[i] + 13, item).right(517, ys[i] + 13, amount));
    target.text(330, ys[4] + 13, 'TOPLAM').right(517, ys[4] + 13, '60.905,29');
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table).slice(0, 4), rows.map(row => row.join(' · ')));
    assert.ok(/TOPLAM · 60\.905,29$/.test(viewOf(table)[4]), viewOf(table)[4]);
});

test('a table with lines around and between its columns alone keeps its rows', async () => {
    const rows = [['Dönem', 'Gün', 'Brüt', 'Fark'], ['Ocak 2019', '27', '9.077,37', ''], ['Mart 2019', '30', '10.006,65', '2.025,26'],
        ['Mayıs 2019', '13', '8.110,00', '95,10'], ['Eylül 2019', '29', '9.330,00', '1.204,00']];
    const xs = [72, 172, 222, 322, 422];
    const write = (own, ys) => rows.reduce((target, cells, i) => cells.reduce((result, text, j) => (text ? result.text(xs[j] + 5, ys[i], text) : result), target), own);
    const ys = [133, 147, 161, 175, 189];
    const view = rows.map(row => row.join(' · '));
    const [table] = tablesOf(await convert(down(across(write(page(), ys), [120, 195], [72, 422]), xs, [120, 195])));
    assert.deepEqual(viewOf(table), view);
    assert.deepEqual(Array.from(table.rows[2].cells, edgesOf), ['rl', 'rl', 'rl', 'rl']);
    // The heading has a line under it
    const [ruled] = tablesOf(await convert(down(across(write(page(), ys), [120, 137, 195], [72, 422]), xs, [120, 195])));
    assert.deepEqual(viewOf(ruled), view);
});

test('rows without a line between them can have nothing in the first column, unless only one has', async () => {
    const xs = [72, 122, 322, 422];
    const ys = [133, 147, 161, 175, 189];
    const convertRows = async rows => {
        const target = page();
        rows.forEach((cells, i) => cells.forEach((text, j) => text && target.text(xs[j] + 5, ys[i], text)));
        return viewOf(tablesOf(await convert(down(across(target, [120, 195], [72, 422]), xs, [120, 195])))[0]);
    };
    const rows = [['Sıra', 'Kalem', 'Tutar'], ['1', 'Asıl alacak', '10.000,00'], ['', 'İşlemiş faiz', '1.500,00'], ['', 'Masraf', '250,00'], ['2', 'Harç', '80,00']];
    assert.deepEqual(await convertRows(rows), rows.map(row => row.join(' · ')));
    // The lines of one row's cells
    assert.equal((await convertRows([['Kalem', '1.000,00', 'evet'], ['', '250,00', 'belki'], ['', '99,50', 'yok']])).length, 1);
});

test('the paragraphs of a row stay whole where a table has lines between its columns', async () => {
    const texts = ['Vergi dairesinin düzenlediği ödeme emri zamanaşımına uğramış bir alacağa dayanmaktadır; bu husus kayıtlarla da sabittir.',
        'Hastanın dosyasında onam formu bulunmadığı gibi aydınlatma yapıldığına dair herhangi bir kayıt da yoktur ve sunulmamıştır.'];
    const target = across(down(page(), [72, 297, 522], [120, 240]), [120, 240]);
    texts.forEach((text, i) => target.paragraph(133, text, { left: 77 + i * 225, right: 292 + i * 225, leading: 14 }));
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), [texts.join(' · ')]);
});

test('a text of two lines in one cell leaves the rows without lines between them apart', async () => {
    const target = page();
    const lines = [['Konu', 'Tespit', 'Tutar'], ['Yıllık izin ücreti (Aralık', 'Bordroda gösterilmiştir.', '7.031,79'], ['dönemi, Eskişehir şubesi)'],
        ['Hafta tatili', 'Tanık anlatımıyla sabittir,', '813,69'], ['', 'belge sunulmamıştır.'], ['Fazla mesai', 'Kayıtlara göredir.', '1.204,00']];
    const ys = lines.map((line, i) => 133 + i * 14 + (i > 0 ? 4 : 0));
    lines.forEach((cells, i) => cells.forEach((text, j) => text && (j === 2 ? target.right(457, ys[i], text) : target.text([77, 237][j], ys[i], text))));
    const view = ['Konu · Tespit · Tutar', 'Yıllık izin ücreti (Aralık dönemi, Eskişehir şubesi) · Bordroda gösterilmiştir. · 7.031,79',
        'Hafta tatili · Tanık anlatımıyla sabittir, belge sunulmamıştır. · 813,69', 'Fazla mesai · Kayıtlara göredir. · 1.204,00'];
    const [table] = tablesOf(await convert(across(target, [120, 138, 212], [72, 462])));
    assert.deepEqual(viewOf(table), view);
});

test('a space between two words where the other rows have their gap doesn\'t part a cell', async () => {
    const target = page();
    const lines = [['Konu', 'Tespit', 'Tutar'], ['Yıllık izin (Aralık 2019', 'Bordroda gösterilmiştir.', '7.031,79'], ['dönemi, Eskişehir şubesi)'],
        ['Tatil günü', 'Tanıkla sabittir; belge', '813,69'], ['', 'sunulmamış, karşı taraf itiraz'], ['', 'etmemiştir.'],
        ['Fazla mesai', 'Puantaja göre hesaplanmıştır.', '20.056,27']];
    const ys = lines.map((line, i) => 133 + i * 14 + (i > 0 ? 4 : 0));
    lines.forEach((cells, i) => cells.forEach((text, j) => text && (j === 2 ? target.right(519, ys[i], text) : target.text([76, 240][j], ys[i], text))));
    const [table] = tablesOf(await convert(across(target, [120, 138, 226], [71, 524])));
    assert.deepEqual(viewOf(table), ['Konu · Tespit · Tutar', 'Yıllık izin (Aralık 2019 dönemi, Eskişehir şubesi) · Bordroda gösterilmiştir. · 7.031,79',
        'Tatil günü · Tanıkla sabittir; belge sunulmamış, karşı taraf itiraz etmemiştir. · 813,69',
        'Fazla mesai · Puantaja göre hesaplanmıştır. · 20.056,27']);
});

test('a form with titles over its choices in a frame stays the lines it is', async () => {
    const choice = ['Karşılayamam', 'Kısmen karşılarım', 'Karşılayabilirim'];
    const boxes = ['[   ]', '[   ]', '[   ]'];
    const lines = [['Giderlere ilişkin beyan ve açıklamalar'], ['(Başvurana giderler hakkında bilgi verilir)'], ['Harç giderlerini'], choice, boxes,
        ['Vekâletname düzenleme masraflarını'], choice, boxes];
    const target = page();
    lines.forEach((texts, i) => texts.forEach((text, j) => target.text([77, 183, 360][j], 135 + i * 16, text)));
    const tables = tablesOf(await convert(across(down(target, [72, 522], [120, 256]), [120, 256], [72, 522])));
    assert.ok(tables.every(({ rows }) => rows.every(({ cells }) => cells.length === 1)));
});

test('a date or an amount broken between two digits in a narrow cell is whole again', async () => {
    const rows = [['17.10.201', '5', '80.066,6', '2'], ['27.11.202', '4', '60.085,2', '4']];
    const [xs, ys] = [[72, 132, 190], [120, 156, 192, 228]];
    const target = across(down(page(), xs, [120, 228]), ys, [72, 190]);
    rows.forEach(([date, year, amount, cents], i) => target.text(75, ys[i] + 13, date).text(99, ys[i] + 27, year)
        .right(187, ys[i] + 13, amount).right(187, ys[i] + 27, cents));
    // Two numbers one under the other
    target.text(75, 205, '20.05.2024').text(99, 219, '5').right(187, 205, '40.066,62').right(187, 219, '3');
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), ['17.10.2015 · 80.066,62', '27.11.2024 · 60.085,24', '20.05.2024 5 · 40.066,62|3']);
    assert.deepEqual(Array.from(table.rows[0].cells, cell => blocksOf(cell)[0].alignment), ['center', 'right']);
});

test('words and amounts broken without a hyphen in narrow cells are whole again; words of their own keep their space', async () => {
    // Cells as wide as the first line of each, with 5 pt beside it and hardly room for more
    const cell = (rows, { size = 12, text = 'Açıklama' } = {}) => {
        const width = Math.max(...rows.flat().map(line => widthOf(line, size))) + 12;
        const xs = [72, 72 + width, 72 + width + 120];
        const heights = rows.map(lines => lines.length * 14 + 8);
        const ys = heights.reduce((all, height) => [...all, all[all.length - 1] + height], [120]);
        const target = down(across(page(), ys, [72, xs[2]]), xs, [120, ys[ys.length - 1]]);
        rows.forEach((lines, i) => {
            lines.forEach((line, k) => target.text(77, ys[i] + 14 + k * 14, line, { size }));
            target.text(xs[1] + 5, ys[i] + 14, text, { size });
        });
        return target;
    };
    const firstOf = async (...rows) => viewOf(tablesOf(await convert(cell(rows)))[0]).map(row => row.split(' · ')[0]);
    assert.deepEqual(await firstOf(['Tale', 'p'], ['Dosy', 'a No'], ['Duru', 'şma'], ['Değe', 'rlen', 'dirm', 'e']), ['Talep', 'Dosya No', 'Duruşma', 'Değerlendirme']);
    assert.deepEqual(await firstOf(['1.250.0', '00,00 T', 'L'], ['97.367,', '62 TL'], ['97.367,', '62']), ['1.250.000,00 TL', '97.367,62 TL', '97.367,62']);
    assert.deepEqual(await firstOf(['Kusur', 'oranı'], ['Taraf', 'bilgisi']), ['Kusur oranı', 'Taraf bilgisi']);
    assert.deepEqual((await firstOf(['1.250,00', '3.400,00'], ['5', '12'])).map(text => text.replace('|', ' ')), ['1.250,00 3.400,00', '5 12']);
});

test('lines of their own in a narrow cell aren\'t joined to one word, amount or date', async () => {
    // The document shows the space a wrapped line ends with, but a line ended by hand has none
    const firstOf = async (rows, { width = Math.max(...rows.flat().map(line => widthOf(line, 12))) + 12, isSpaced = true } = {}) => {
        const target = page();
        const xs = [72, 72 + width, 72 + width + 120];
        const ys = rows.reduce((all, lines) => [...all, all[all.length - 1] + lines.length * 14 + 8], [120]);
        down(across(target, ys, [72, xs[2]]), xs, [120, ys[ys.length - 1]]);
        rows.forEach((lines, i) => {
            lines.forEach((line, k) => target.text(77, ys[i] + 14 + k * 14, line));
            target.text(xs[1] + 5, ys[i] + 14, 'Not');
        });
        for (let i = 0; isSpaced && i < 12; i++) target.text(72, 500 + i * 18, 'Bu satır uzun bir paragrafın parçasıdır ve sonunda boşluk vardır her zaman ama ');
        return viewOf(tablesOf(await convert(target))[0]).map(row => row.split(' · ')[0].replace('|', ' '));
    };
    assert.deepEqual(await firstOf([['Başvuru', 'tarihi'], ['Sicil', 'kaydı']]), ['Başvuru tarihi', 'Sicil kaydı']);
    assert.deepEqual(await firstOf([['Müvekkil', 'adı'], ['Vekil', 'no']]).then(rows => rows[0]), 'Müvekkil adı');
    assert.deepEqual(await firstOf([['Dos', 'ya'], ['Tar', 'af']]), ['Dosya', 'Taraf']);
    // Not either where another word of the column is broken
    assert.deepEqual(await firstOf([['Tale', 'p'], ['Kira', 'yeri']]), ['Talep', 'Kira yeri']);
    // Abbreviations and units have no vowel, as the rest of a word can have none
    for (const lines of [['Toplam', 'kdv'], ['Talep', 'hk.'], ['Depo', 'm²'], ['Dosya', 'pdf']]) assert.deepEqual(await firstOf([lines], { isSpaced: false }), [lines.join(' ')]);
    // An amount that runs over the cell's edge didn't start on the line above
    assert.deepEqual(await firstOf([['12', '5,00']], { width: 22.4 }), ['12 5,00']);
    // A date is one only with its year
    assert.deepEqual(await firstOf([['12.05.', '2024']]), ['12.05.2024']);
    assert.deepEqual(await firstOf([['12.05.20', '24']]), ['12.05.2024']);
});

test('a word a little wider than its cell leaves the next cell its text', async () => {
    const xs = [72, 124, 224, 324];
    const target = page().table(xs, YS, [['', 'Açıklama', 'Tutar'], ['1', 'Kira', '5,00'], ['2', 'Aidat', '6,00']]);
    target.text(80, 133, 'Miktarla');
    assert.ok(80 + 8 * 6 > xs[1]);
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), ['Miktarla · Açıklama · Tutar', '1 · Kira · 5,00', '2 · Aidat · 6,00']);
});

test('amounts hardly wider than their cells stay in these, a space from each other', async () => {
    const xs = [72, 222, 282, 342, 402];
    const target = page().table(xs, [120, 138, 156], []);
    const rows = [['Kira alacağı', '1.404.631,00', '1.052.885,00', '38.165,00'], ['Aidat borcu', '96.332,00', '3.608.010,00', '2.446.395,00']];
    // Set to the right, against the cells' sides
    rows.forEach((row, i) => row.forEach((text, j) => (j === 0 ? target.text(77, 133 + i * 18, text, { size: 9.5 }) : target.right(xs[j + 1] + 0.8, 133 + i * 18, text, { size: 9.5 }))));
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), rows.map(row => row.join(' · ')));
});

// ---- Rows of prose side by side ----------------------------------------------------------------

const CLAIMS = [
    ['Teslim edilen makinenin ayıplı olduğu ve iki kez onarım gördüğü ileri sürülmüştür.', 'Makine çalışır halde teslim edilmiş ve tutanak karşı tarafça imzalanmıştır, ayrıca yapılan onarım bakım niteliğindedir ve ayıp değildir.'],
    ['İhtarnamenin süresinde gönderildiği savunulmuştur ve bu nedenle hak düşürücü sürenin geçmediği, talebin de süresinde olduğu iddia edilmiştir.', 'İhtar yanlış adrese gönderilmiştir.'],
    ['Cezai şartın ödenmesi gerektiği belirtilmiştir.', 'Cezai şart fahiştir ve indirilmelidir, taraflar arasındaki sözleşme de buna engel değildir çünkü hüküm karşılıklı değildir.']
];
/** Rows of texts from column to column, each under the longest cell of the one before; gives back their ends */
const writeRows = (target, columns, rows, y, { leading = 14, gap = 0, size = 11 } = {}) => rows.map(cells =>
    (y = Math.max(...cells.map((text, i) => (text ? target.paragraph(y, text, { ...columns[i], size, leading, justify: true }) : y))) + gap));
const SIDES = [{ left: 76, right: 290 }, { left: 304, right: 518 }];

test('claims beside their answers stay rows, with lines or without, and what follows stays under them', async () => {
    const closing = 'Bu nedenlerle davanın reddini dileriz.';
    for (const [gap, isRuled] of [[0, false], [7, false], [0, true], [4, true]]) {
        const target = new PdfPage().text(76, 84, 'Tarafların beyanları karşılaştırmalı olarak aşağıda sunulmuştur, buna göre:');
        target.text(76, 110, 'Davacı iddiası', { font: 'B', size: 11 }).text(304, 110, 'Cevabımız', { font: 'B', size: 11 });
        const end = writeRows(target, SIDES, CLAIMS, 124, { gap }).pop();
        if (isRuled) target.line(70, 100, 524, 100).line(70, 113, 524, 113).line(70, end - 8, 524, end - 8);
        target.text(76, end + 16, closing);
        const parsed = await convert(target);
        const [table, ...more] = tablesOf(parsed);
        assert.equal(more.length, 0);
        assert.deepEqual(viewOf(table).map(row => row.replace(/\|/g, ' ')), ['Davacı iddiası · Cevabımız', ...CLAIMS.map(row => row.join(' · '))]);
        assert.equal(outline(parsed).pop(), closing);
        assert.ok(!codesOf(parsed).includes('pdfColumns'));
        assert.deepEqual([edgesOf(table.rows[0].cells[0]), edgesOf(table.rows[1].cells[1])], isRuled ? ['tb', 't'] : ['', '']);
    }
});

test('a table of prose in three columns keeps its rows between rules, in a frame and as wide as its cells', async () => {
    const columns = [{ left: 76, right: 110 }, { left: 130, right: 318 }, { left: 330, right: 518 }];
    const rows = CLAIMS.map((row, i) => [String(i + 1), ...row]);
    for (const isFramed of [false, true]) {
        const target = new PdfPage().text(76, 84, 'Taraflar aşağıdaki değişiklikleri görüşmüştür.');
        ['Madde', 'Mevcut hüküm', 'Önerilen hüküm'].forEach((text, i) => target.text(columns[i].left, 110, text, { font: 'B', size: 11 }));
        const end = writeRows(target, columns, rows, 124).pop();
        for (const y of isFramed ? [98, end - 6] : [98, 114, end - 6]) target.line(70, y, 524, y);
        if (isFramed) target.line(70, 98, 70, end - 6).line(524, 98, 524, end - 6);
        const parsed = await convert(target.text(72, end + 24, 'Taraflar bunu kabul eder.'));
        const [table] = tablesOf(parsed);
        assert.deepEqual(viewOf(table).map(row => row.replace(/\|/g, ' ')), ['Madde · Mevcut hüküm · Önerilen hüküm', ...rows.map(row => row.join(' · '))]);
        assert.ok(!codesOf(parsed).includes('pdfColumns'));
    }
});

test('claims beside their answers go on over the page in the same table, with the row the page cuts', async () => {
    const first = new PdfPage();
    for (let y = 72; y < 560; y += 16) first.text(76, y, 'Boş satır.');
    first.text(76, 590, 'İddia', { font: 'B', size: 11 }).text(304, 590, 'Cevap', { font: 'B', size: 11 });
    const end = writeRows(first, SIDES, CLAIMS, 604).pop();
    writeRows(first, SIDES, [['Zararın kapsamının ve tutarının tam da', 'Zarar bir raporla açıkça ortaya konmuş']], end);
    const second = new PdfPage().text(76, 72, 'İddia', { font: 'B', size: 11 }).text(304, 72, 'Cevap', { font: 'B', size: 11 });
    const next = writeRows(second, SIDES, [['belirlenmediği, hesabın yenilenmesi gerektiği belirtilmiştir.', 'dayanaklarıyla gösterilmiştir.'], CLAIMS[2]], 86).pop();
    second.paragraph(next + 20, `Sonuç bölümü. ${BODY} ${BODY}`, { left: 76, right: 518 });
    const tables = tablesOf(await convert([first, second]));
    assert.equal(tables.length, 1);
    assert.deepEqual(viewOf(tables[0]).slice(-2).map(row => row.replace(/\|/g, ' ')), [
        'Zararın kapsamının ve tutarının tam da belirlenmediği, hesabın yenilenmesi gerektiği belirtilmiştir. · Zarar bir raporla açıkça ortaya konmuş dayanaklarıyla gösterilmiştir.',
        CLAIMS[2].join(' · ')
    ]);
});

test('claims beside their answers go on over the page where only one side of the cut row does', async () => {
    const first = new PdfPage();
    for (let y = 72; y < 560; y += 16) first.text(76, y, 'Boş satır.');
    const end = writeRows(first, SIDES, CLAIMS, 590).pop();
    writeRows(first, SIDES, [['Zarar hiç doğmamıştır.', 'Zarar bir raporla açıkça ortaya konmuş']], end);
    const second = new PdfPage();
    const next = writeRows(second, SIDES, [['', 'olup bu rapor dosyaya sunulmuş ve karşı tarafa da usulünce tebliğ edilmiştir.'], ...CLAIMS], 86).pop();
    second.paragraph(next + 20, `Sonuç bölümü. ${BODY} ${BODY}`, { left: 76, right: 518 });
    const parsed = await convert([first, second]);
    const [table, ...others] = tablesOf(parsed);
    assert.equal(others.length, 0);
    assert.deepEqual(viewOf(table).slice(-4).map(row => row.replace(/\|/g, ' ')), [
        'Zarar hiç doğmamıştır. · Zarar bir raporla açıkça ortaya konmuş olup bu rapor dosyaya sunulmuş ve karşı tarafa da usulünce tebliğ edilmiştir.',
        ...CLAIMS.map(row => row.join(' · '))
    ]);
    assert.ok(outline(parsed).pop().startsWith('Sonuç bölümü.'));
});

test('claims beside answers on a wide page, each as wide as the other, are no two pages', async () => {
    const target = new PdfPage({ size: [842, 595] });
    // On both sides of the sheet's middle, with the same margins
    writeRows(target, [{ left: 60, right: 360 }, { left: 481, right: 781 }], [...CLAIMS, ...CLAIMS], 80, { gap: 4 });
    assert.deepEqual(tablesOf(await convert(target)).map(viewOf), [[...CLAIMS, ...CLAIMS].map(row => row.join(' · '))]);
});

test('two texts in columns under one headline and between two rules are read one after the other', async () => {
    const target = new PdfPage().line(72, 60, 523, 60).centered(80, 'Örnek Bülten', { font: 'B', size: 16 }).line(72, 90, 523, 90);
    const side = (rows, area) => rows.reduce((y, text) => target.paragraph(y, text, { ...area, size: 11, leading: 14, justify: true }), 110);
    side(CLAIMS.map(([text]) => text), SIDES[0]);
    side(CLAIMS.map(([, text]) => text), SIDES[1]);
    const parsed = await convert(target.line(72, 330, 523, 330));
    assert.equal(tablesOf(parsed).length, 0);
    assert.ok(codesOf(parsed).includes('pdfColumns'));
    assert.deepEqual(outline(parsed).filter(text => /\p{L}/u.test(text)), ['Örnek Bülten', ...CLAIMS.map(([text]) => text), ...CLAIMS.map(([, text]) => text)]);
});

test('two pages printed side by side on a sheet are read one after the other', async () => {
    const half = { left: 54, right: 366 };
    const next = { left: 475, right: 787 };
    const text = (target, y, own, area) => target.paragraph(y, own, { ...area, size: 8.5, leading: 12.2, justify: true });
    const left = new PdfPage({ size: [842, 595] }).text(170, 64, 'ÖRNEK DİLEKÇE', { font: 'B', size: 9 });
    let y = 83;
    for (const [label, value] of [['DAVACI', ': Çiçek Örnekoğlu'], ['VEKİLİ', ': Av. İsim Soyisim, Örnek Mah. 12/5'], ['KONU', ': Alacak istemi']]) {
        left.text(57, y, label, { font: 'B', size: 8.5 }).text(138, y, value, { size: 8.5 });
        y += 12.2;
    }
    y = text(left, y + 8, `${BODY} ${BODY} ${BODY}`, half);
    left.table([54, 82, 260, 366], [y, y + 16, y + 32], []);
    ['Sıra', 'Kalem', 'Tutar', '1', 'Kira alacağı', '12.500,00'].forEach((own, i) => left.text([60, 88, 266][i % 3], y + 11 + 16 * Math.floor(i / 3), own, { size: 8 }));
    text(left, y + 50, `İlk sayfanın sonu. ${BODY}`, half);
    y = text(left, 64, `Sonraki sayfanın başı. ${BODY} ${BODY} ${BODY}`, next);
    left.text(690, y + 14, 'Davacı Vekili', { size: 8.5 }).text(686, y + 26.2, 'Av. İsim Soyisim', { size: 8.5 }).text(475, y + 52, 'Ek-1: Örnek belge', { size: 8.5 });
    const parsed = await convert(left);
    const all = outline(parsed);
    const at = start => all.findIndex(own => own.startsWith(start));
    assert.deepEqual([at('DAVACI→: Çiçek Örnekoğlu') > 0, all.includes('<Sıra · Kalem · Tutar / 1 · Kira alacağı · 12.500,00>')], [true, true], all.join('\n'));
    const order = ['ÖRNEK', 'DAVACI', 'KONU', BODY.slice(0, 20), '<Sıra', 'İlk', 'Sonraki', 'Davacı Vekili', 'Av.', 'Ek-1'].map(at);
    assert.deepEqual(order, [...order].sort((a, b) => a - b), all.join('\n'));
    assert.ok(order[0] >= 0 && codesOf(parsed).includes('pdfColumns'));
});

test('labels beside values and signatures on a wide page are no two pages', async () => {
    const target = new PdfPage({ size: [842, 595] });
    const rows = [['Dosya numarası', '2024/00 Esas'], ['Davacı', 'Çiçek Örnekoğlu'], ['Davalı', 'Örnek Yapı Limited Şirketi'], ['Konu', 'Kira bedelinin tespiti'], ['Teslim alan', 'Teslim eden']];
    rows.forEach((row, i) => row.forEach((own, j) => target.text([54, 475][j], 80 + 18 * i, own)));
    assert.deepEqual(outline(await convert(target)).filter(own => /\p{L}/u.test(own)), rows.map(row => row.join('→')));
});

test('the heading over a table whose rows are colored in turn is its first row', async () => {
    const xs = [72, 298, 378, 522];
    const rows = [['Kalem', 'Miktar', 'Tutar'], ['Nakliye', '4', '1.250,00'], ['Depolama', '31', '840,50'], ['Sigorta', '2', '96.300,00'], ['Boya', '17', '7.410,00']];
    for (const isRuled of [true, false]) {
        const target = page();
        // Every other row under the first one has a color, cell by cell
        for (const y of [133, 159]) xs.slice(1).forEach((x, i) => target.fill(xs[i], y, x, y + 13, '0.9 0.9 0.9'));
        if (isRuled) target.line(72, 107, 522, 107).line(72, 120, 522, 120);
        rows.forEach((row, i) => row.forEach((text, j) => target.text(xs[j] + 5, 117 + i * 13, text, { size: 11, ...(i === 0 && { font: 'B' }) })));
        assert.deepEqual(viewOf(tablesOf(await convert(target))[0]), rows.map(row => row.join(' · ')));
    }
    // A label and its value over it are none
    const target = page();
    for (const y of [133, 159]) xs.slice(1).forEach((x, i) => target.fill(xs[i], y, x, y + 13, '0.9 0.9 0.9'));
    [['Dosya No:', '2024/1 Esas', ''], ...rows.slice(1)].forEach((row, i) => row.forEach((text, j) => target.text(xs[j] + (j > 0 && i === 0 ? 12 : 5), 117 + i * 13, text, { size: 11, ...(i === 0 && { font: 'B' }) })));
    assert.deepEqual(viewOf(tablesOf(await convert(target))[0]), rows.slice(1).map(row => row.join(' · ')));
});

test('rows under one label at the left stay rows, with lines between them or without', async () => {
    const xs = [72, 200, 345, 408];
    const rows = [['Grup', 'Kalem', 'Birim', 'Bedel'], ['Taşınma', 'Nakliye', 'adet', '1.250,00'], ['', 'Depolama', 'gün', '840,50'], ['', 'Sigorta', 'saat', '96.300,00'], ['Onarım', 'Boya', 'm²', '7.410,00'], ['', 'Tesisat', 'adet', '15.020,75']];
    for (const isRuled of [true, false]) {
        const target = page();
        rows.forEach((row, i) => row.forEach((text, j) => text && (j === 3 && i > 0 ? target.right(517, 115 + i * 19, text, { size: 11 }) : target.text(xs[j] + 5, 115 + i * 19, text, { size: 11 }))));
        for (const y of [102, 121, 216]) target.line(72, y, 522, y);
        if (isRuled) target.line(200, 140, 522, 140).line(200, 159, 522, 159).line(72, 178, 522, 178).line(200, 197, 522, 197);
        const [table] = tablesOf(await convert(target));
        assert.deepEqual(viewOf(table).map(row => row.replace('^', '')), rows.map(row => row.join(' · ')));
        assert.equal(edgesOf(table.rows[1].cells[1]), isRuled ? 'tb' : 't');
        assert.equal(edgesOf(table.rows[1].cells[0]), isRuled ? 'tb' : 't');
    }
});

test('a line over the sum of a few columns parts only the sum from the rows over it', async () => {
    const xs = [72, 230, 330, 430];
    const rows = [['Kalem', 'Miktar', 'Birim', 'Tutar'], ['Boya', '4', '1.250,00', '5.000,00'], ['Sıva', '3', '840,50', '2.521,50'], ['Kapı', '6', '2.000,00', '12.000,00'], ['Pencere', '1', '3.400,00', '3.400,00'], ['Toplam', '', '', '22.921,50']];
    const target = page();
    rows.forEach((row, i) => row.forEach((text, j) => text && target.text(xs[j], 116 + i * 14, text, { size: 11 })));
    target.line(72, 104, 522, 104).line(72, 120, 522, 120).line(330, 176, 522, 176).line(72, 193, 522, 193);
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), rows.map(row => row.join(' · ')));
    assert.equal(edgesOf(table.rows[5].cells[3]), 'tb');
    assert.equal(edgesOf(table.rows[5].cells[0]), 'b');
});

test('a label at the middle of the rows it goes for isn\'t cut from the first of them', async () => {
    const target = page();
    const rows = [['Grup', 'Kalem', 'Tutar'], ['', 'Nakliye', '1.250,00'], ['Taşınma', 'Depolama', '840,50'], ['', 'Sigorta', '300,00'], ['Onarım', 'Boya', '7.410,00']];
    rows.forEach((row, i) => row.forEach((text, j) => text && target.text([77, 205, 440][j], 115 + i * 19, text, { size: 11 })));
    for (const y of [102, 121, 178, 197]) target.line(72, y, 522, y);
    target.line(200, 140, 522, 140).line(200, 159, 522, 159);
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), ['Grup · Kalem · Tutar', 'Taşınma · Nakliye · 1.250,00', '^ · Depolama · 840,50', '^ · Sigorta · 300,00', 'Onarım · Boya · 7.410,00']);
});

test('rows under one label keep their own where the label or a text goes on in the next line', async () => {
    const xs = [77, 205, 350, 440];
    const target = page();
    for (const y of [102, 121, 222]) target.line(72, y, 522, y);
    const lines = [[115, ['Grup', 'Kalem', 'Tarih', 'Tutar']], [134, ['Taşınma ve', 'Nakliye', '01.02.2024', '1.250,00']], [147, ['depolama']], [152, ['', 'Depo kirası', '03.02.2024', '840,50']], [170, ['', 'Sigorta', '05.02.2024', '300,00']],
        [188, ['Onarım', 'Boya ile duvarların', '07.02.2024', '7.410,00']], [201, ['', 'sıvanması']], [217, ['', 'Tesisat', '09.02.2024', '150,75']]];
    for (const [y, texts] of lines) texts.forEach((text, j) => text && target.text(xs[j], y, text, { size: 11 }));
    assert.deepEqual(viewOf(tablesOf(await convert(target))[0]).map(row => row.replace('|', ' ')), ['Grup · Kalem · Tarih · Tutar', 'Taşınma ve depolama · Nakliye · 01.02.2024 · 1.250,00', ' · Depo kirası · 03.02.2024 · 840,50',
        ' · Sigorta · 05.02.2024 · 300,00', 'Onarım · Boya ile duvarların sıvanması · 07.02.2024 · 7.410,00', ' · Tesisat · 09.02.2024 · 150,75']);
});

test('the rest of a row the page\'s end cuts goes back to it where its label isn\'t written again', async () => {
    const xs = [72, 208, 522];
    const [first, second] = [page({ after: 0 }), new PdfPage()];
    for (let y = 100; y < 690; y += 18) first.text(72, y, 'Boş satır.');
    first.table(xs, [700, 716, 746, 762], []);
    [['Bölüm', 'İçerik'], ['Usul', 'Süresinde itiraz edilmiştir.']].forEach((row, i) => row.forEach((text, j) => first.text(xs[j] + 5, 712 + i * 16, text, { size: 11, ...(i === 0 && { font: 'B' }) })));
    first.text(77, 758, 'Zarar', { size: 11 }).text(213, 758, 'Kiracı aylık aidat borcunu makul bir süre tanıyarak yetkili makama ibraz', { size: 10.5 });
    second.table(xs, [70, 86, 118, 134], []).text(77, 82, 'Bölüm', { size: 11, font: 'B' }).text(213, 82, 'İçerik', { size: 11, font: 'B' })
        .text(213, 98, 'etmiştir, dosyada buna ilişkin belge yoktur.', { size: 10.5 }).text(213, 113, 'Servis formu', { size: 10.5 })
        .text(77, 130, 'Sonuç', { size: 11 }).text(213, 130, 'Ret', { size: 11 });
    const tables = tablesOf(await convert([first, second]));
    assert.equal(tables.length, 1);
    assert.deepEqual(viewOf(tables[0]).slice(-2), ['Zarar · Kiracı aylık aidat borcunu makul bir süre tanıyarak yetkili makama ibraz etmiştir, dosyada buna ilişkin belge yoktur.|Servis formu', 'Sonuç · Ret']);
});

test('two rows of values between two lines, and labels that had room beside them, stay rows', async () => {
    const xs = [72, 162, 252, 342];
    const head = ['Dönem', 'Brüt', 'Net'];
    for (const rows of [[['07/2015', '2.723.720,00', '25.434,00'], ['09/2016', '168,00', '856,00']], [['1', '2.613.404,70 TL', '10,00 TL'], ['2', '1.076.247,27 TL', '5,00 TL']]]) {
        const target = page().line(72, 107, 342, 107).line(72, 120, 342, 120).line(72, 146, 342, 146).line(72, 107, 72, 146).line(342, 107, 342, 146);
        [head, ...rows].forEach((row, i) => row.forEach((text, j) => (j > 0 && i > 0 ? target.right(xs[j + 1] - 5, 117 + i * 12.7, text, { size: 11 }) : target.text(xs[j] + 5, 117 + i * 12.7, text, { size: 11 }))));
        assert.deepEqual(viewOf(tablesOf(await convert(target))[0]), [head, ...rows].map(row => row.join(' · ')));
    }
    const target = page().line(72, 107, 522, 107).line(72, 160, 522, 160).line(72, 107, 72, 160).line(522, 107, 522, 160);
    const form = [['Taraf', 'Örnek İnşaat Ltd. Şti.'], ['Düzenleme Tarihi', '23 Kasım 2018'], ['Teslim Alan', ''], ['Telefon', '0(000) 000 00 00']];
    form.forEach((row, i) => row.forEach((text, j) => text && target.text([77, 222][j], 118 + i * 12.7, text, { size: 11 })));
    assert.deepEqual(viewOf(tablesOf(await convert(target))[0]), form.map(row => row.join(' · ')));
});

test('a remark in brackets under a label stays in its row', async () => {
    const target = page().line(72, 107, 402, 107).line(72, 172, 402, 172).line(72, 107, 72, 172).line(402, 107, 402, 172);
    for (const [y, texts] of [[118, ['Tebligat', 'Elden verildi,']], [130.7, ['', 'imza alındı']], [150, ['Başka yol', 'Posta']], [164.5, ['(Belirtiniz)', 'Kargo']]]) texts.forEach((text, j) => text && target.text([77, 222][j], y, text, { size: 11 }));
    const [table] = tablesOf(await convert(target));
    assert.ok(!viewOf(table).some(row => row.startsWith('(Belirtiniz)')), viewOf(table).join('\n'));
});

test('a heading and a name over two lines stay in their cells in a frame without lines between its rows', async () => {
    const xs = [77, 240, 330];
    const target = page().line(72, 107, 402, 107).line(72, 136, 402, 136).line(72, 165, 402, 165).line(72, 107, 72, 165).line(402, 107, 402, 165);
    [['Alacaklı', 'Ödeme', 'Tutar'], ['', 'Tarihi', '(TL)'], ['Örnek İnşaat Sanayi ve Ticaret', '01.02.2024', '12.500,00'], ['Limited Şirketi']].forEach((row, i) =>
        row.forEach((text, j) => text && target.text(xs[j], 118 + i * 12.7 + (i > 1 ? 3 : 0), text, { size: 11 })));
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table).map(row => row.replace(/\|/g, ' ')), ['Alacaklı · Ödeme Tarihi · Tutar (TL)', 'Örnek İnşaat Sanayi ve Ticaret Limited Şirketi · 01.02.2024 · 12.500,00']);
});

test('a label at the middle of its value is written before it, one at its top stays there', async () => {
    const value = ['Kiracı kira bedelini her ayın beşinci gününe kadar', 'yatırır. Onarımlar on beş gün içinde yapılır, ama', 'bunları kiradan düşer.'];
    const long = ['Örnek Mahallesi, Uzun Cadde, Kısa Sokak, No: 14 Daire', '9, Örnekkent'];
    const expected = ['Yer→Örnek Mah. 108. Sok.', `Açıklama→${value.join(' ')}`, `Adres→${long.join(' ')}`, 'Tarih→07/02/2017'];
    for (const isMiddle of [true, false]) {
        const target = page({ after: 300 });
        let y = 118;
        for (const [label, lines] of [['Yer', ['Örnek Mah. 108. Sok.']], ['Açıklama', value], ['Adres', long], ['Tarih', ['07/02/2017']]]) {
            target.text(77, y + (isMiddle ? (lines.length - 1) * 6.3 : 0), label, { size: 11, font: 'B' });
            lines.forEach((text, i) => target.text(222, y + i * 12.6, text, { size: 11 }));
            y += lines.length * 12.6 + 2;
        }
        assert.deepEqual(outline(await convert(target)).slice(1, -1), expected, isMiddle ? 'middle' : 'top');
    }
});

test('numbers and labels under the end of another text stay with their own', async () => {
    const answer = ['Müvekkil bu nedenle takip başlatmak zorunda kalmış, takip ise', 'itirazla durmuştur.'];
    const write = (target, labels, y, gap) => {
        [[labels[0], y], [labels[1], y + 32 + gap], [labels[2], y + 48 + 2 * gap]].forEach(([label, at]) => target.text(72, at, label));
        target.text(150, y, answer[0]).text(150, y + 16, answer[1]).text(150, y + 32 + gap, 'Görüşmeler sonuçsuz kalmıştır.').text(150, y + 48 + 2 * gap, 'Dava açılmıştır.');
        return target.paragraph(y + 90, BODY);
    };
    // The page before ends in the middle of a sentence, whose rest is as full as a value's own lines
    for (const labels of [['2.', '3.', '4.'], ['b)', 'c)', 'd)'], ['Vekili', 'Davalı', 'Konu']]) {
        const first = page({ after: 0 });
        for (let y = 140; y < 740; y += 20) first.text(150, y, 'Kısa satır.');
        first.text(72, 760, 'Kira').text(150, 760, 'Taraflar arasındaki uyuşmazlık kira bedelinin ödenip ödenmediği,');
        const second = new PdfPage().text(150, 72, 'Örnek Bankasının kayıtlarından da açıkça anlaşılmakta olup');
        write(second, labels, 88, 0);
        assert.ok(outline(await convert([first, second])).some(text => text.startsWith(`${labels[0]}→Müvekkil`)), labels[0]);
    }
    // Items whose lines are set in, the last ones nearly as full as the others
    const items = page({ after: 0 });
    const item = ['Davacının süresinde yaptığı bildirimin sonuçları bakımından ise', 'taraflar arasındaki sözleşmenin ilgili bütün hükümleri aynen ve', 'öteki yazılı kurallar da orada birlikte gözetilip uygulanır.'];
    ['II-', 'a-', 'b-'].reduce((y, number) => {
        if (number === 'II-') items.text(72, y, `II- ${item[0]}`);
        else items.text(72, y, number).text(100, y, item[0]);
        const rest = number === 'b-' ? [item[1], ...item.slice(1)] : item.slice(1);
        rest.forEach((text, k) => items.text(100, y + 15 * (k + 1), text));
        return y + 45;
    }, 120);
    assert.equal(outline(await convert(items)).slice(1).join(' ').replace(/→/g, ' '), ['II-', ...item, 'a-', ...item, 'b-', item[0], item[1], ...item.slice(1)].join(' '));
    // A finished sentence over them
    const intro = page({ after: 0 }).text(150, 120, 'Kira bedelinin ödenmediği banka kayıtlarından anlaşılmaktadır.');
    write(intro, ['Vekili', 'Davalı', 'Konu'], 136, 0);
    assert.match(outline(await convert(intro)).join(' '), /anlaşılmaktadır\. Vekili→Müvekkil/);
    // One that ends inside a value of several lines, or only a short form of a word, is no other text
    const form = page({ after: 0 });
    [['Adres', ['Çiçek Örnekoğlu (T.C. Kimlik No: 00000000000), Yeni Örnek Mah.', 'Uzun Sk. No: 12/5 Örnekkent']], ['Konu', ['Kira bedelinin tespiti ve kiralananın tahliyesi istemidir, bu', 'arabuluculuğa da ayrıca ve süresinde başvurulmuş bulunmaktadır.', 'Kiralananın boşaltılması da birlikte ve terditli olarak bugünkü', 'dilekçemizle açıkça istenmiştir ve harcı bugün yatırılmıştır ama', 'makbuzu sonra sunulacaktır.']]]
        .reduce((y, [label, lines]) => {
            form.text(72, y + (lines.length - 1) * 7, label);
            lines.forEach((text, k) => form.text(150, y + k * 14, text));
            return y + lines.length * 14 + 8;
        }, 120);
    assert.deepEqual(outline(await convert(form)).slice(1).map(text => text.split('→')[0]), ['Adres', 'Konu']);
    // Values right under each other, each with its label at its middle
    const close = page({ after: 0 });
    const values = ['Örnek Mahallesi, Uzun Cadde, Kısa Sokak, No: 14 Daire 9', 'Örnekkent'];
    ['Tebligat adresi', 'Öteki adresi', 'Eski adresi'].forEach((label, i) => {
        close.text(72, 127 + i * 34, label);
        values.forEach((text, k) => close.text(180, 120 + i * 34 + k * 14, text));
    });
    assert.deepEqual(outline(await convert(close)).slice(1), ['Tebligat adresi', 'Öteki adresi', 'Eski adresi'].map(label => `${label}→${values.join(' ')}`));
});

test('labels and quantities at the middle of amounts broken over two lines are written before them', async () => {
    const rows = [['Kalem', 'Adet', ['Tutar']], ['Nakliye', '34', ['2.765.587,6', '0 TL']], ['Boya', '21', ['3.151.661,0', '2 TL']], ['Tesisat', '8', ['570,61 TL']], ['Sigorta', '5', ['2.968.841,1', '8 TL']]];
    const target = page({ after: 320 });
    rows.forEach(([label, count, value], i) => {
        const y = 118 + i * 32;
        target.text(77, y, label, { size: 11 }).text(200, y, count, { size: 11 });
        value.forEach((text, k) => target.text(240, y + (k - (value.length - 1) / 2) * 12.6, text, { size: 11 }));
    });
    const lines = outline(await convert(target)).slice(1, -1).filter(text => /\p{L}/u.test(text));
    assert.deepEqual(lines, rows.map(([label, count, value]) => `${label}→${count}→${value.join('')}`));
    // Not where a further cell stands level with the amount's first line
    const more = page({ after: 320 });
    rows.slice(1).forEach(([label, , value], i) => {
        const y = 118 + i * 32;
        more.text(77, y, label, { size: 11 }).text(420, y - (value.length - 1) * 6.3, 'Ödendi', { size: 11 });
        value.forEach((text, k) => more.text(240, y + (k - (value.length - 1) / 2) * 12.6, text, { size: 11 }));
    });
    assert.ok(!outline(await convert(more)).some(text => /Ödendi 0 TL/.test(text)));
    // The wide spaces of a justified line are no gap between cells
    const wide = page({ after: 320 });
    const text = 'Kiracı bu sözleşmede yazılı kira bedelini her ayın ilk beş günü içinde banka hesabına yatırır ve bunu geciktirirse ' +
        'muvaffakiyetsizleştirilemeyeceklerdenmişsinizcesine sorumlu olur, ayrıca doğacak bütün giderleri de karşılar.';
    [118, 190].forEach((y, i) => wide.text(77, y + (wide.paragraph(y, text, { left: 115, right: 518, size: 11, leading: 12.6, justify: true }) - y - 12.6) / 2, String(i + 1), { size: 11 }));
    assert.deepEqual(outline(await convert(wide)).slice(1, -1), ['1', '2'].map(own => `${own}→${text}`));
    // Nor what stands after further cells, such as boxes to tick
    const form = page({ after: 320 });
    ['1.', '2.', '3.'].forEach((number, i) => {
        const y = 118 + i * 34;
        form.text(77, y + 7, number).text(110, y, 'Site yönetimi, ortak alanların bakımını aksatmaktadır, kira').text(110, y + 14, 'bedeli de ödenmektedir.');
        form.text(456, y + 7, 'o Evet').text(502, y + 7, 'o Hayır');
    });
    assert.ok(!outline(await convert(form)).some(text => /Hayır bedeli/.test(text)));
});

// ---- Rows and columns that only the text shows ------------------------------------------------

const PLACES = [77, 150, 330, 430];
const NAMES = ['No', 'Açıklama', 'Vade', 'Tutar'];
const DUES = [['1', 'Kira alacağı', '05.03.2021', '12.500,00'], ['2', 'Aidat borcu', '17.04.2021', '950,25'], ['3', 'Keşif harcı', '21.05.2022', '1.250,00'], ['4', 'Tebligat gideri', '09.06.2022', '84,50']];

/** Rows of text at some places, a cell's further lines after a | */
function writeCells(target, places, rows, y, { step = 18, leading = 12, size = 10, font } = {}) {
    for (const row of rows) {
        const cells = row.map(text => text.split('|'));
        cells.forEach((texts, i) => texts.forEach((text, k) => text && target.text(places[i], y + k * leading, text, { size, font })));
        y += step + (Math.max(...cells.map(({ length }) => length)) - 1) * leading;
    }
    return y;
}

const rowsOf = rows => rows.map(row => row.map(text => text.replace(/\|/g, ' ')).join(' · '));
const flat = table => viewOf(table).map(row => row.replace(/\|/g, ' '));

test('one line is enough for a table: the one under its heading, around it or between its columns', async () => {
    const rows = [...DUES.slice(0, 2), ['3', 'Keşif harcı ile bilirkişi ücretinin|yarısı', '21.05.2022', '1.250,00'], DUES[3]];
    const end = 120 + 18 * 5 + 12;
    const styles = {
        'under the heading': target => target.line(72, 124, 522, 124),
        'a frame and a line under the heading': target => across(down(target, [72, 522], [106, end]), [106, 124, end]),
        'over and under it and under the heading': target => across(target, [106, 124, end]),
        'only between the columns': target => down(target, [140, 322, 422], [106, end])
    };
    for (const [style, draw] of Object.entries(styles)) {
        const target = page();
        writeCells(target, PLACES, [NAMES], 120, { font: 'B' });
        writeCells(target, PLACES, rows, 138);
        const tables = tablesOf(await convert(draw(target)));
        assert.equal(tables.length, 1, style);
        assert.deepEqual(flat(tables[0]), rowsOf([NAMES, ...rows]), style);
    }
});

test('numbers at the right under names at the left stay in the columns of these', async () => {
    const target = across(page(), [106, 124, 200]);
    const names = [['Hizmet Kalemi', 77], ['Miktar', 262], ['Birim Fiyat', 320], ['Tutar', 426]];
    names.forEach(([text, x]) => target.text(x, 120, text, { size: 10, font: 'B' }));
    const rows = [['Yol yardımı', '98', '875.563,03', '716,03'], ['Güvenlik hizmeti', '144', '207,26', '2.101.927,54'], ['Boya ve badana', '8', '4.130.419,22', '26,41'], ['Mantolama', '91', '8.280,51', '295,44']];
    rows.forEach(([label, ...values], i) => {
        target.text(77, 140 + i * 16, label, { size: 10 });
        values.forEach((value, k) => target.right([312, 418, 517][k], 140 + i * 16, value, { size: 10 }));
    });
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), rowsOf([names.map(([text]) => text), ...rows]));
});

test('a text over two columns at their left is a cell over both, with their names under it', async () => {
    const target = across(page(), [106, 142, 206]);
    [['Dönem', 77, 118], ['Ödenen', 180, 118], ['Ödenmesi Gereken', 350, 118], ['Asıl', 180, 136], ['Ek', 265, 136], ['Asıl', 350, 136], ['Ek', 440, 136]].forEach(([text, x, y]) => target.text(x, y, text, { size: 10, font: 'B' }));
    const rows = [['Ocak 2020', '66,65', '6.816,91', '5.158,11', '4.346,32'], ['Mart 2021', '913,05', '165,33', '71,74', '633,88'], ['Nisan 2022', '12,00', '4,10', '895,00', '1.000,01']];
    rows.forEach(([label, ...values], i) => {
        target.text(77, 156 + i * 18, label, { size: 10 });
        values.forEach((value, k) => target.right([255, 340, 430, 517][k], 156 + i * 18, value, { size: 10 }));
    });
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(Array.from(table.rows[0].cells, cell => [cellText(cell), cell.colspan || 1]), [['Dönem', 1], ['Ödenen', 2], ['Ödenmesi Gereken', 2]]);
    assert.deepEqual(viewOf(table).slice(1), ['^ · Asıl · Ek · Asıl · Ek', ...rowsOf(rows)]);
});

test('the title of a part under the heading, over the first line, is a row', async () => {
    const target = page();
    writeCells(target, PLACES, [NAMES], 120, { font: 'B' });
    const rows = [['A. Yıllık giderler ve harçlar'], ...DUES.slice(0, 2), ['B. Sonradan doğan alacaklar'], ...DUES.slice(2)];
    writeCells(target, PLACES, rows, 138);
    for (let i = 0; i <= rows.length; i++) target.line(72, 124 + i * 18, 522, 124 + i * 18);
    const [table, ...others] = tablesOf(await convert(target));
    assert.equal(others.length, 0);
    assert.deepEqual(Array.from(table.rows, row => Array.from(row.cells, cellText).filter(Boolean).join(' · ')), rowsOf([NAMES, ...rows]));
});

test('a sentence, a title or another heading between two tables of the same width parts them', async () => {
    for (const between of ['Taraflar aşağıdaki kalemlerde de anlaşmıştır.', '']) {
        const target = page({ after: 500 });
        let y = 120;
        for (const names of [NAMES, ['Sıra', 'Belge', 'Tarih', 'Bedel']]) {
            writeCells(target, PLACES, [names], y, { font: 'B' });
            writeCells(target, PLACES, DUES, y + 18);
            for (const line of [4, 22, 40, 58, 76]) target.line(72, y + line, 522, y + line);
            y += 94;
            if (between && names === NAMES) target.text(100, y + 4, between, { size: 10 });
            if (between) y += 26;
        }
        const tables = tablesOf(await convert(target));
        assert.deepEqual(tables.map(flat), [rowsOf([NAMES, ...DUES]), rowsOf([['Sıra', 'Belge', 'Tarih', 'Bedel'], ...DUES])]);
    }
});

test('three columns with their names in bold over numbers are a table without lines, signatures and labels stay text', async () => {
    const target = page();
    writeCells(target, PLACES, [NAMES], 120, { font: 'B' });
    writeCells(target, PLACES, DUES, 138);
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), rowsOf([NAMES, ...DUES]));
    assert.ok(Array.from(table.rows).every(row => Array.from(row.cells, edgesOf).every(edges => edges === '')));

    const signatures = page();
    writeCells(signatures, [90, 250, 410], [['Ayşe Örnek', 'Mehmet Deneme', 'Zeynep Kurgu']], 120, { font: 'B' });
    writeCells(signatures, [90, 250, 410], [['Kiraya veren', 'Kiracı', 'Kefil'], ['Ankara', 'İzmir', 'Bursa'], ['12.03.2021', '12.03.2021', '12.03.2021'], ['İmza', 'İmza', 'İmza']], 134, { step: 14 });
    const labels = page();
    writeCells(labels, [77, 200], [['Davacı', 'Ayşe Örnek'], ['Vekili', 'Av. Mehmet Deneme'], ['Konu', 'Alacak'], ['Harca esas değer', '12.500,00 TL']], 120);
    const contents = page();
    writeCells(contents, [77, 100, 500], [['1.', 'Olaylar', '1'], ['2.', 'Hukuki nedenler', '4'], ['3.', 'Deliller', '9'], ['4.', 'Sonuç ve istem', '12']], 120);
    for (const other of [signatures, labels, contents]) assert.equal(tablesOf(await convert(other)).length, 0);
});

test('a line under a page\'s header, a heading or over a note makes no table of the text beside it', async () => {
    const header = new PdfPage().text(72, 40, 'Büro Dosyası 53-274', { size: 9 }).right(523, 40, '20 Eylül 2017', { size: 9 }).line(72, 45, 523, 45);
    writeCells(header, [72, 178], [['Borçlu', 'Örnek Ambalaj San. ve Tic. A.Ş.'], ['Adresi', 'Deneme Mah. Kurgu Cad. No: 22'], ['Talep Tutarı', '940.590,87 TL']], 80, { step: 14, size: 11 });
    const heading = new PdfPage().text(72, 90, 'TARAFLAR VE KONU', { font: 'B' }).line(72, 95, 523, 95);
    writeCells(heading, [72, 178], [['Davacı', 'Ayşe Örnek'], ['Davalı', 'Mehmet Deneme'], ['Konu', 'Alacak']], 112, { size: 11 });
    const note = page().line(72, 600, 216, 600);
    writeCells(note, [72, 84], [['1', 'Bkz. ekte sunulan sözleşme.'], ['2', 'Bkz. bilirkişi raporu.']], 612, { step: 11, size: 8 });
    const closed = new PdfPage().text(72, 40, 'Av. Ayşe Örnek', { size: 9 }).right(523, 40, '1', { size: 9 }).line(72, 45, 523, 45).text(230, 80, 'BİLİRKİŞİ RAPORU', { font: 'B' });
    writeCells(closed, [72, 178], [['Alacaklı', ': Mehmet Deneme'], ['Borçlu', ': Örnek Ambalaj San. ve Tic. A.Ş.'], ['Talep Tutarı', ': 940.590,87 TL']], 110, { step: 21, size: 11 });
    closed.text(220, 200, 'Madde 1 - KONU', { font: 'B', size: 11 }).line(72, 205, 523, 205);
    for (const target of [header, heading, note, closed]) {
        target.paragraph(300, BODY);
        assert.equal(tablesOf(await convert(target)).length, 0);
    }
});

test('lists beside each other with lines between them aren\'t cut into rows', async () => {
    const target = page().line(222, 110, 222, 260).line(372, 110, 372, 260);
    const items = ['Vergi levhası', 'Kira sözleşmesi', 'Keşif tutanağı', 'Tapu kaydı'];
    [77, 227, 377].forEach((x, column) => items.forEach((text, i) => target.text(x, 124 + i * (30 + column * 2), '-').text(x + 14, 124 + i * (30 + column * 2), `${text} ${column + 1}`)));
    const content = outline(await convert(target)).join(' ');
    const at = column => items.map(text => content.indexOf(`${text} ${column}`));
    for (const column of [1, 2, 3]) assert.deepEqual(at(column), [...at(column)].sort((a, b) => a - b));
    assert.ok(Math.max(...at(1)) < Math.min(...at(2)) && Math.max(...at(2)) < Math.min(...at(3)), content);
});

test('a table whose columns only the text tells goes on where a page\'s texts put them elsewhere', async () => {
    const sheet = (rows, heading) => {
        const target = new PdfPage();
        let y = 84;
        target.line(72, 72, 522, 72);
        if (heading) {
            writeCells(target, PLACES, [NAMES], y, { font: 'B' });
            target.line(72, 90, 522, 90);
            y = 104;
        }
        for (const [no, text, code, sum] of rows) {
            target.text(77, y, no, { size: 10 }).text(150, y, text, { size: 10 }).right(360 + widthOf(code, 10) / 2, y, code, { size: 10 }).right(517, y, sum, { size: 10 });
            y += 18;
        }
        return target.line(72, y - 12, 522, y - 12);
    };
    const rows = Array.from({ length: 41 }, (_, i) => [`${i + 1}`, `Kira alacağı ${i + 1}`, i % 2 ? 'Büro Dosyası No: 12' : 'Ek 4', `${100 + i},50`]);
    const rest = [['42', 'Keşif harcı ile bilirkişi', 'E-1', '1.250.000,00'], ['43', 'Tapu harcı', 'E-22', '84,50'], ['44', 'Posta gideri', 'E-3', '12,00']];
    const last = sheet(rest);
    last.paragraph(400, BODY);
    const tables = tablesOf(await convert([sheet(rows, true), last]));
    assert.equal(tables.length, 1);
    assert.deepEqual(flat(tables[0]), rowsOf([NAMES, ...rows, ...rest]));
});

test('a bold label over two lines is one row\'s, a lone one with room before it is a row', async () => {
    const target = down(across(page(), [106, 196]), [72, 522], [106, 196]);
    [['Aylık Bedel', 118], ['Kiralananın', 135.2], ['Cinsi', 147.2], ['Kiracının', 164.4], ['Adresi', 176.4]].forEach(([text, y]) => target.text(77, y, text, { size: 10, font: 'B' }));
    [['12.500,00 TL', 118], ['Mesken', 135.2], ['Örnek Mahallesi, Deneme Sokak No: 9', 164.4]].forEach(([text, y]) => target.text(150, y, text, { size: 10 }));
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(flat(table), ['Aylık Bedel · 12.500,00 TL', 'Kiralananın Cinsi · Mesken', 'Kiracının Adresi · Örnek Mahallesi, Deneme Sokak No: 9']);
});

test('names in the middle of their columns tell where these part', async () => {
    const target = across(page(), [106, 124, 196]);
    const edges = [72, 162, 322, 422, 522];
    NAMES.forEach((name, i) => target.right((edges[i] + edges[i + 1] + widthOf(name, 10)) / 2, 119, name, { size: 10, font: 'B' }));
    DUES.forEach((row, i) => row.forEach((text, k) => target.text(edges[k] + 5, 137 + i * 18, text, { size: 10 })));
    const [table] = tablesOf(await convert(target));
    const widths = table.columnWidths.map(width => width / table.columnWidths.reduce((sum, other) => sum + other, 0) * 450);
    [90, 160, 100, 100].forEach((width, i) => assert.ok(Math.abs(widths[i] - width) < 2, widths.join(' ')));
});

test('the rows under a heading in two levels stay rows where no line parts them from it', async () => {
    const target = across(page(), [106, 161]);
    [['Dönem', 77, 118], ['Ödenen', 281, 118], ['Ödenmesi Gereken', 410, 118], ['Asıl', 216, 130], ['Ek', 305, 130], ['Asıl', 389, 130], ['Ek', 479, 130]].forEach(([text, x, y]) => target.text(x, y, text, { size: 10, font: 'B' }));
    const rows = [['Ocak 2020', '66,65', '6.816,91', '5.158,11', '4.346,32'], ['Mart 2021', '913,05', '165,33', '71,74', '633,88']];
    rows.forEach(([label, ...values], i) => {
        target.text(77, 142 + i * 12, label, { size: 10 });
        values.forEach((value, k) => target.right([254, 341, 427, 517][k], 142 + i * 12, value, { size: 10 }));
    });
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(flat(table).slice(-2), rowsOf(rows));
    assert.equal(table.rows.length, 4);
});

test('names over room to sign in two boxes beside each other stay in one row, and texts that start level tell no middle', async () => {
    const boxes = down(across(page(), [106, 236]), [72, 297, 522], [106, 236]);
    [['DAVACI', 'DAVACI VEKİLİ', 118], ['Ad Soyad', 'Av. Örnek İsim', 195], ['İmza', 'e-imza', 221]].forEach(([left, right, y]) => boxes.text(77, y, left, { size: 11 }).text(302, y, right, { size: 11 }));
    assert.equal(tablesOf(await convert(boxes))[0].rows.length, 1);
    const frame = down(across(page(), [106, 136], [72, 372]), [72, 372], [106, 136]);
    [['Ek 1', 'Ek 2'], ['Ek 3', 'Ek 4']].forEach(([left, right], i) => frame.text(77, 117 + i * 14, left).text(227, 117 + i * 14, right));
    const [{ columnWidths: [first, second] }] = tablesOf(await convert(frame));
    assert.ok(Math.abs(first - second) < 8, `${first} ${second}`);
});

test('a page\'s header over its line is no heading of the table under it', async () => {
    const target = new PdfPage().text(74, 40, 'Av. Ayşe Örnek', { size: 9 }).right(521, 40, 'Hukuk Bürosu', { size: 9 }).line(72, 45, 522, 45).line(77, 70, 500, 70);
    writeCells(target, PLACES, [NAMES], 65, { font: 'B' });
    writeCells(target, PLACES, DUES, 83);
    const [table, ...others] = tablesOf(await convert(target));
    assert.equal(others.length, 0);
    assert.deepEqual(flat(table), rowsOf([NAMES, ...DUES]));
});

test('names that wrap close beside each other stay in their cells between drawn lines', async () => {
    const xs = [72, 162, 191, 220, 249, 278, 307, 336];
    const target = down(across(page(), [106, 134, 160], [72, 336]), xs, [106, 160]);
    target.text(100, 124, 'Ölçüt', { size: 10 });
    ['A', 'B', 'C', 'D', 'E', 'F'].forEach((name, i) => target.text(xs[i + 1] + 5.5, 118, 'Adayı', { size: 10 }).text(xs[i + 1] + 11, 130, name, { size: 10 }));
    ['Ödeme Planı', '22', '92', '40', '64', '59', '85'].forEach((text, i) => target.text(xs[i] + 5, 150, text, { size: 10 }));
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(flat(table), ['Ölçüt · Adayı A · Adayı B · Adayı C · Adayı D · Adayı E · Adayı F', 'Ödeme Planı · 22 · 92 · 40 · 64 · 59 · 85']);
});

test('two columns of text under a page\'s header line are read one after the other', async () => {
    const right = 'Örnek Asliye Hukuk Mahkemesi 2011/1234 Esas';
    const target = new PdfPage().text(72, 40, 'Büro Dosyası 79-452', { size: 9 }).text(312, 40, right, { size: 211 / widthOf(right, 1) }).line(72, 45, 523, 45);
    const words = Array.from({ length: 24 }, (_, i) => `${BODY.split(' ')[i % 12].toLowerCase()} örnek${i}`);
    let y = target.paragraph(76, `Birinci ${words.join(' ')} son1.`, { left: 72, right: 282, size: 11 });
    target.paragraph(y + 8, `İkinci ${words.join(' ')} son2.`, { left: 72, right: 282, size: 11 });
    y = target.paragraph(82, `Üçüncü ${words.join(' ')} son3.`, { left: 312, right: 523, size: 11 });
    target.paragraph(y + 14, `Dördüncü ${words.join(' ')} son4.`, { left: 312, right: 523, size: 11 });
    const parsed = await convert(target);
    assert.equal(tablesOf(parsed).length, 0);
    const content = outline(parsed).join(' ');
    const at = ['Birinci', 'son1.', 'İkinci', 'son2.', 'Üçüncü', 'son3.', 'Dördüncü', 'son4.'].map(word => content.indexOf(word));
    assert.deepEqual(at, [...at].sort((a, b) => a - b), content);
});

test('a label going for rows between lines that leave it out stays in their table', async () => {
    const target = across(across(page(), [107, 126, 184, 262]), [146, 165, 204, 223, 243], [162, 522]);
    const places = [77, 167, 400];
    const rows = [['', 'Kira sözleşmesi', 'Celp edilecek'], ['', 'Trafik kazası raporu', 'Sunuldu'], ['Davacı', 'Tapu kaydı', 'Celp edilecek'],
        ['', 'Fotoğraflar', 'Celp edilecek'], ['', 'Vergi levhası', 'Bekleniyor'], ['', 'Bilirkişi raporu', 'Bekleniyor'], ['İhbar Olunan', 'Tanık listesi', 'Celp edilecek']];
    writeCells(target, places, [['Taraf', 'Delil', 'Durumu']], 116, { font: 'B' });
    writeCells(target, places, rows, 136, { step: 19.45 });
    const [table, ...others] = tablesOf(await convert(target));
    assert.equal(others.length, 0);
    assert.equal(flat(table)[0], 'Taraf · Delil · Durumu');
    assert.equal(table.rows.length, 8);
});

test('a bold label that wraps between lines drawn across is one row, with the label beside its value', async () => {
    const target = across(page(), [106, 124, 156, 174]);
    const bold = { size: 10, font: 'B' };
    target.text(77, 118, 'Taraf', bold).text(167, 118, 'Örnek A.Ş.', { size: 10 }).text(303, 118, 'Hâkim', bold).text(393, 118, 'Ayşe Örnek', { size: 10 });
    target.text(77, 136, 'Son Duruşma', bold).text(77, 150, 'Tarihi', bold).text(167, 136, '14/08/2017', { size: 10 }).text(303, 136, 'Celse', bold).text(393, 136, '9', { size: 10 });
    target.text(77, 168, 'Harç', bold).text(167, 168, '616,05 TL', { size: 10 }).text(303, 168, 'Salon', bold).text(393, 168, 'B-37', { size: 10 });
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(flat(table), ['Taraf · Örnek A.Ş. · Hâkim · Ayşe Örnek', 'Son Duruşma Tarihi · 14/08/2017 · Celse · 9', 'Harç · 616,05 TL · Salon · B-37']);
});

test('lines that leave out a label going for several rows part these, wherever the label stands', async () => {
    const target = across(across(page(), [106, 124, 184, 202]), [139, 154, 169], [172, 522]);
    const places = [77, 177, 404];
    writeCells(target, places, [['Taraf', 'Delil', 'Durumu']], 118, { size: 8.5, font: 'B' });
    target.text(77, 156, 'Davalı', { size: 8.5 });
    const rows = [['', 'Veraset ilamı', 'Celp edilecek'], ['', 'İhtarname sureti (aslı gibidir) ve ekleri', 'Celp edilecek'], ['', 'Ayşe Örnek adına tapu kaydı', 'Bekleniyor'], ['', 'Epikriz raporu', 'Sunuldu'], ['İhbar Olunan', 'Tanık listesi', 'Celp edilecek']];
    writeCells(target, places, rows, 133.6, { step: 15, size: 8.5 });
    const [table] = tablesOf(await convert(target));
    const values = flat(table).map(row => row.split(' · ').slice(1).join(' · '));
    assert.deepEqual(values, [['Delil', 'Durumu'], ...rows.map(row => row.slice(1))].map(row => row.join(' · ')));
});

test('a list with arrows between a heading\'s lines stays a list', async () => {
    const target = page({ after: 420 }).line(72, 110, 522, 110).line(72, 247, 522, 247);
    ['Muayene kaydı (4 adet)', 'Yangın raporu', 'Asansör bakım kartı', 'Bakım kartı (1 adet)'].forEach((text, i) => target.text(72, 127 + i * 26.5, '»', { size: 11 }).text(96, 127 + i * 26.5, text, { size: 11 }));
    target.text(240, 243, 'Sigorta Yükümlülüğü', { size: 11, font: 'B' });
    target.text(72, 264, 'a)', { size: 11 }).text(91, 264, 'Diğer taraftan belgeler ekte sunulmuştur.', { size: 11 });
    assert.equal(tablesOf(await convert(target)).length, 0);
});

test('a caption in other letters over a heading, and a stretched line after the last row, stay out of a table', async () => {
    const target = new PdfPage().line(72, 122, 522, 122);
    target.text(240, 100, 'Tablo 4. Gizlilik', { size: 11 });
    writeCells(target, PLACES, [NAMES], 116);
    writeCells(target, PLACES, DUES, 137);
    const words = ['Mirasçılar,', '5', 'Ocak', '2019', 'tarihinde', 'örnek', 'belgeyi'];
    const room = (450 - words.reduce((sum, word) => sum + widthOf(word, 10), 0)) / (words.length - 1);
    words.reduce((x, word) => {
        target.text(x, 209, word, { size: 10 });
        return x + widthOf(word, 10) + room;
    }, 72);
    target.text(72, 227, 'elden teslim etmiştir.', { size: 10 });
    const [table, ...others] = tablesOf(await convert(target));
    assert.equal(others.length, 0);
    assert.deepEqual(flat(table), rowsOf([NAMES, ...DUES]));
});

test('paragraphs that start level in a frame are cells beside each other, also without a line between them', async () => {
    const target = across(down(page({ after: 420 }), [72, 522], [106, 240]), [106, 240]);
    const text = (x, y, lines) => lines.forEach((line, i) => target.text(x, y + i * 14, line, { size: 11 }));
    text(77, 119, ['Solbir belgeler ekte sunulmuş ve', 'incelenmesi talep olunmuş bu', 'nedenle dava açılmıştır.']);
    text(302, 119, ['Sağbir davalı süresinde cevap ve', 'delillerini sunmuş olup bütün', 'iddiaları reddetmiştir ve ayrıca', 'takas talebinde bulunmuştur.']);
    text(77, 180, ['Soliki tanık anlatımları açıkça', 'davacı tarafın beyanlarını tam', 'olarak doğrulamıştır.']);
    text(302, 180, ['Sağiki tanıkların beyanı yeterli', 'görülmemiştir çünkü taraflarla', 'yakınlıkları bulunmaktadır.']);
    const rows = flat(tablesOf(await convert(target))[0]).map(row => row.split(' · '));
    assert.deepEqual(rows.map(row => row.map(cell => cell.split(' ')[0])), [['Solbir', 'Sağbir'], ['Soliki', 'Sağiki']]);
});

test('a label half a line off its text still tells its column, and a wide cell parts no table', async () => {
    const target = across(page(), [106, 125, 185, 228]);
    writeCells(target, [78, 132, 330], [['Madde', 'Mevcut Metin', 'Önerilen Metin']], 118, { size: 8, font: 'B' });
    const left = ['Kira bedeli her yıl yenilenir ve taraflara ayrıca', 'bildirilir', 'Kiracı depozitoyu sözleşme tarihinde öder ve'];
    const right = ['Kira bedeli iki yılda bir yenilenir ve taraflara', 'ayrıca yazılı olarak bildirilir ve kayda geçer', 'Kiracı depozitoyu iki taksitte ödeyebilir ve ek'];
    left.concat('makbuz alır').forEach((text, i) => target.text(132, 137 + i * 14.5, text, { size: 8 }));
    right.concat('makbuz alır').forEach((text, i) => target.text(330, 137 + i * 14.5, text, { size: 8 }));
    target.text(97, 158.7, '3', { size: 8 });
    target.text(94, 210, '28', { size: 8 }).text(132, 202.7, 'Tebligat elden yapılır ve', { size: 8 }).text(132, 217.2, 'kayda geçer', { size: 8 }).text(330, 202.7, 'Tebligat posta ile yapılır', { size: 8 }).text(330, 217.2, 've kayda geçer', { size: 8 });
    const [table] = tablesOf(await convert(target));
    assert.equal(table.columnWidths.length, 3);
    assert.equal(table.rows.length, 3);
});

// ---- How the texts of cells are aligned -------------------------------------------------------

const ALIGNED = { l: (own, [from], y, text, options, margin) => own.text(from + margin, y, text, options), r: (own, [, to], y, text, options, margin) => own.right(to - margin, y, text, options),
    c: (own, [from, to], y, text, options) => own.text((from + to - widthOf(text, 12)) / 2, y, text, options) };
/** Rows of texts, each set as the letters of its row in `how` say, in the columns between xs */
function set(target, xs, top, rows, how, margin = 5.4) {
    rows.forEach((cells, i) => cells.forEach((text, j) => {
        if (text) ALIGNED[how[Math.min(i, how.length - 1)][j]](target, [xs[j], xs[j + 1]], top + i * 18 + 13, text, i === 0 ? { font: 'B' } : {}, margin);
    }));
    return target;
}
const letterOf = ({ alignment }) => (alignment === 'justify' ? 'l' : alignment[0]);
const alignedOf = table => Array.from(table.rows, row => Array.from(row.cells, cell => letterOf(blocksOf(cell)[0])).join(''));
const levels = (count, top = 120) => Array.from({ length: count + 1 }, (_, i) => top + i * 18);

test('the rows under a heading colored cell by cell are parted, also where no line is between them', async () => {
    const target = page();
    const [xs, top, bottom] = [[72, 132, 252, 402, 522], 120, 240];
    xs.slice(1).forEach((x, i) => target.fill(xs[i], top, x - 0.1, top + 18, '0.95 0.95 0.95'));
    target.line(72, top, 522, top).line(72, top + 18.3, 522, top + 18.3).line(72, bottom, 522, bottom).line(72, top, 72, bottom).line(522, top, 522, bottom);
    const rows = [['No', 'Vade', 'Ödenecek', 'Bakiye'], ['1', '01.01.2021', '2.159.796,09', '204,21'], ['2', '26.02.2021', '132,73', '-'], ['3', '12.03.2021', '543,47', '1.267,10'], ['4', '22.04.2021', '878,83', '13.774,56']];
    rows.forEach((cells, i) => cells.forEach((text, k) => target.text((xs[k] + xs[k + 1] - widthOf(text, 11)) / 2, top + 13 + i * 24, text, { size: 11, font: i === 0 ? 'B' : 'T' })));
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), rows.map(cells => cells.join(' · ')));
});

test('evidence with a party named beside the first of its lines alone is one row a line', async () => {
    const target = page();
    for (const y of [120, 140, 262]) target.line(72, y, 522, y, 1);
    const rows = [['Taraf', 'Delil', 'Durumu'], ['Davalı', 'Veraset ilamı', 'Sunuldu'], ['', 'Kaza raporu', 'Celp edilecek'], ['', 'İmza sirküleri', 'Sunuldu'], ['Müdahil', 'Nüfus kayıt örneği', 'Sunuldu'], ['', 'Tapu kaydı', 'Bekleniyor'], ['', 'Mesaj dökümü', 'Sunuldu']];
    rows.forEach((cells, i) => cells.forEach((text, k) => text && target.text([80, 180, 415][k], 134 + i * 20, text, { size: 10, font: i === 0 || k === 0 ? 'B' : 'T' })));
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), rows.map(cells => cells.join(' · ')));
});

test('a form in a frame has a row for each bold label, also beside a blank or a long value', async () => {
    const target = page();
    target.line(72, 120, 522, 120).line(72, 236, 522, 236).line(72, 120, 72, 236).line(180, 120, 180, 236).line(522, 120, 522, 236);
    const rows = [['Aylık Kira', ['12.500,00 TL']], ['Kefil', []], ['Kiracının Adresi', ['Örnek Mahallesi, Uzun Sokak No:5']], ['Demirbaşlar', ['Kombi', 'Ankastre fırın', '2 adet klima']], ['Kullanım Şekli', ['Mesken']]];
    let y = 134;
    for (const [label, values] of rows) {
        target.text(77, y, label, { size: 10, font: 'B' });
        values.forEach((text, i) => target.text(185, y + i * 15, text, { size: 10 }));
        y += values.length > 1 ? 42 : 13;
    }
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), rows.map(([label, values]) => `${label} · ${values.join('|')}`));
});

test('headings that fill their column beside prose have a row each', async () => {
    const target = page({ after: 0 });
    const heads = ['Tebligat Adresleri', 'Sözleşme Süresi', 'Devir Yasağı', 'Mücbir Sebepler', 'Yıllık İzin'];
    const starts = [];
    let y = 154;
    heads.forEach((head, i) => {
        starts.push(y);
        target.text(77, y, head, { size: 10, font: 'B' });
        y = target.paragraph(y, `Taraf ${i + 1} ${BODY.toLowerCase()} Ayrıca ${BODY.toLowerCase()}`, { left: 172, right: 517, size: 10, leading: 14, justify: true });
    });
    for (const at of [120, 140, y - 6]) target.line(72, at, 522, at);
    for (const x of [72, 167, 522]) target.line(x, 120, x, y - 6);
    target.text(77, 134, 'Başlık', { size: 10, font: 'B' }).text(172, 134, 'Değerlendirme', { size: 10, font: 'B' });
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table).map(row => row.split(' ').slice(0, 5).join(' ')).slice(1), heads.map((head, i) => `${head} · Taraf ${i + 1}`));
});

test('a page\'s header is no row of the colored table that goes on under it', async () => {
    const pages = [0, 1, 2].map(number => {
        const target = new PdfPage();
        target.text(72, 40, 'Ref: 263-79', { size: 10 }).right(522, 40, 'Örnek Konut Kooperatifi', { size: 10 });
        if (number === 0) target.paragraph(90, `${BODY} ${BODY} ${BODY}`);
        for (let i = 0; i < (number === 0 ? 5 : 4); i++) {
            const top = (number === 0 ? 400 : 100) + i * 80;
            const texts = number > 0 && i === 0 ? ['Madde', 'Mevcut Metin', 'Önerilen Metin'] : [`m. ${number}${i}`, 'Kira bedeli peşin ödenir.', 'Kira bedeli ay sonunda ödenir.'];
            [72, 132, 332, 522].slice(0, 3).forEach((x, k) => target.fill(x, top, [132, 332, 522][k] - 0.1, top + 80, i % 2 ? '0.8 0.84 0.92' : '0.91 0.92 0.96').text(x + 6, top + 64, texts[k], { size: 11 }));
        }
        return target;
    });
    const parsed = await convert(pages);
    assert.ok(!tablesOf(parsed).some(table => viewOf(table).some(row => /Ref:|Kooperatifi/.test(row))));
});

test('a column of a table is set the way its texts of different widths are level', async () => {
    const align = async (place, heading, values = ['12,5', '1.250,00', '99,0', '104.250,00'], right = 372) => {
        const target = page();
        const [xs, ys] = [[72, 222, right, 522], [120, 140, 160, 180, 200, 220]];
        for (const y of ys) target.line(72, y, 522, y);
        for (const x of xs) target.line(x, 120, x, 220);
        const names = ['Ay', 'Ocak', 'Şubat ayı', 'Mart', 'Nisan'];
        names.forEach((name, i) => target.text(77, ys[i] + 14, name, { size: 10 }));
        [heading, ...values].forEach((text, i) => target.text(place(widthOf(text, 10)), ys[i] + 14, text, { size: 10 }));
        const [table] = tablesOf(await convert(target));
        return Array.from(table.rows, ({ cells }) => blocksOf(cells[1])[0].alignment);
    };
    assert.deepEqual(await align(() => 227, 'Tutar'), Array(5).fill('left'));
    assert.deepEqual(await align(width => 297 - width / 2, 'Tutar'), Array(5).fill('center'));
    assert.deepEqual(await align(width => 367 - width, 'Tutar'), Array(5).fill('right'));
    // The heading at the left of a narrow column can end level with most of the units in its middle
    assert.deepEqual((await align(width => (width === 25 ? 227 : 242 - width / 2), 'Birim', ['saat', 'saat', 'saat', 'ad.'], 262)).slice(1), Array(4).fill('center'));
    // Those all as wide are level at both ends: a heading of another width in the middle tells nothing of them
    assert.deepEqual((await align(width => (width > 40 ? 227 : 257 - width / 2), 'Tel.', Array(4).fill('0(000) 210 34 28'), 292)).slice(1), Array(4).fill('left'));
});

test('columns part where the lines drawn cell by cell meet, however the texts stand', async () => {
    const target = page();
    const xs = [72, 252, 392, 522];
    for (const y of [120, 140, 200]) xs.slice(1).forEach((x, i) => target.line(xs[i], y, x, y));
    const rows = [['Dönem', 'Ödenen', 'Kalan'], ['Ocak 2021', '12.500,00', '1,10'], ['Şubat 2021', '1.250,00', '20,15'], ['Mart 2021', '99,00', '300,00']];
    rows.forEach((cells, i) => cells.forEach((text, k) => target.text(k === 0 ? 77 : xs[k + 1] - 5 - widthOf(text, 10), 134 + i * 20, text, { size: 10 })));
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), rows.map(cells => cells.join(' · ')));
    assert.deepEqual(Array.from(table.columnWidths, Math.round), [180, 140, 130]);
});

test('a text that fills its column up to a word\'s space from the next one parts from it', async () => {
    const target = page({ after: 0 });
    for (const y of [120, 138, 262]) target.line(72, y, 522, y);
    const size = 11;
    const left = ['Kiracı bedeli ödemediğini bildirmiştir', 'ama buna karşı çıkmıştır.', 'Kefil sözleşmeyi imzalamadığını söyler', 've imzayı kabul etmez.', 'Taraflar arasında başka bir anlaşma yok', 've belge sunulmamıştır.'];
    const x = 77 + Math.max(...left.map(text => widthOf(text, size))) + size * 0.57;
    target.line(72, 120, 72, 262).line(522, 120, 522, 262).text(130, 133, 'İddia', { font: 'B', size }).text(x + 60, 133, 'Yanıt', { font: 'B', size });
    left.forEach((text, i) => {
        const y = 151 + i * 13 + Math.floor(i / 2) * 9;
        target.text(77, y, text, { size }).text(x, y, i % 2 ? 'bildirilmiştir.' : 'Kiraya veren bunu reddetmiş ve', { size });
    });
    const [table] = tablesOf(await convert(target));
    assert.ok(table.rows.every(({ cells }) => cells.length === 2), viewOf(table).join(' / '));
    assert.ok(viewOf(table)[1].startsWith(`${left[0]} ${left[1]} · Kiraya veren`), viewOf(table).join(' / '));
});

test('the rows of amounts under a heading of two rows are parted where only the columns are ruled', async () => {
    const xs = [72, 172, 262, 352, 522];
    for (const count of [2, 5]) {
        const target = page();
        const bottom = 150 + count * 13;
        target.line(72, 120, 522, 120).line(72, bottom, 522, bottom);
        for (const x of [72, 172, 352, 522]) target.line(x, 120, x, bottom);
        target.line(262, 133, 262, bottom);
        const bold = { size: 10, font: 'B' };
        target.text(110, 130, 'Ay', bold).text(222, 130, 'Kira Bedeli (TL)', bold).text(420, 130, 'Fark', bold).text(200, 143, 'Ödenen', bold).text(285, 143, 'Ödenecek', bold);
        const rows = [['Ocak 2023', '7.043,77', '839.359,46', '62,06'], ['Nisan 2024', '48.243,71', '378.815,83', '35.449,62'], ['Mayıs 2024', '190,32', '29.989,50', '893,04'], ['Haziran 2024', '328,26', '22.632,97', '29.485,65'], ['Eylül 2024', '33.227,90', '14.359,97', '853.795,60']].slice(0, count);
        rows.forEach((cells, i) => cells.forEach((text, k) => target.text(k === 0 ? 77 : xs[k + 1] - 5 - widthOf(text, 10), 158 + i * 13, text, { size: 10 })));
        const view = viewOf(tablesOf(await convert(target))[0]);
        assert.deepEqual(view.slice(-count), rows.map(cells => cells.join(' · ')));
        assert.equal(view.length, count + 2);
    }
});

test('a table\'s first row without a color ends at the line next to it, not at one over the title above', async () => {
    const target = new PdfPage();
    target.text(72, 47, 'Örnek Hukuk Birimi', { size: 10 }).line(72, 52, 522, 52).centered(82, 'KİRA SÖZLEŞMESİ', { font: 'B', size: 16 }).line(72, 91, 522, 91, 1);
    const rows = [['Aylık Kira', '789,57 TL'], ['Kiracı', 'Ayşe Örnek'], ['Depozito', '1.250,00 TL'], ['Kefil', 'Mehmet Örnek'], ['Süre', '12 ay']];
    rows.forEach(([label, value], i) => {
        const top = 91 + i * 42;
        if (i % 2) target.fill(72, top, 172, top + 42, '0.87 0.92 0.96').fill(172, top, 522, top + 42, '0.87 0.92 0.96');
        target.text(78, top + 25, label, { font: 'B', size: 11 }).text(180, top + 25, value, { size: 11 });
    });
    target.paragraph(340, BODY);
    const parsed = await convert(target);
    assert.ok(outline(parsed).includes('KİRA SÖZLEŞMESİ'), outline(parsed).join('|'));
    assert.ok(viewOf(tablesOf(parsed)[0]).includes('Aylık Kira · 789,57 TL'));
});

test('two rows of one line each between two lines aren\'t put into one', async () => {
    const target = page();
    target.line(72, 120, 522, 120).line(72, 134, 522, 134).line(72, 160, 522, 160);
    const xs = [76, 230, 280, 415, 518];
    const row = (y, cells, font) => cells.forEach((text, k) => target.text(k > 2 ? xs[k] - widthOf(text, 10) : xs[k], y, text, { size: 10, font }));
    row(130, ['Hizmet Kalemi', 'Birim', 'Miktar', 'Birim Fiyat', 'Tutar'], 'B');
    const rows = [['Cam değişimi', 'ay', '144', '92.654,13 TL', '3.946.917,24 TL'], ['Zemin etüdü', 'ad.', '40', '456,91 TL', '3.754.781,93 TL']];
    rows.forEach((cells, i) => row(144 + i * 12, cells));
    const parsed = await convert(target);
    assert.deepEqual(viewOf(tablesOf(parsed)[0]).slice(-2), rows.map(cells => cells.join(' · ')));
});

test('labels and values side by side in two lines are two rows where only the columns are ruled', async () => {
    const target = page();
    const xs = [152, 203, 324, 381, 470];
    target.line(152, 118, 470, 118).line(152, 152, 470, 152);
    for (const x of xs) target.line(x, 118, x, 152);
    const rows = [['Harç', '109,52 TL', 'Kâtip', 'Alp Örnek'], ['Süre', '2 hafta', 'Hâkim', 'Can Örnek']];
    rows.forEach((cells, i) => cells.forEach((text, k) => target.text(xs[k] + 8, 131 + i * 15, text, { size: 8 })));
    const parsed = await convert(target);
    assert.deepEqual(viewOf(tablesOf(parsed)[0]), rows.map(cells => cells.join(' · ')));
});

test('codes of nearly one width in the middle of their cells are centered', async () => {
    const page = new PdfPage();
    const rows = [['Tarih', 'Belge No', 'Tutar'], ...['A-1977', 'F-1111', 'B-0474', 'C-9515'].map((code, i) => [`0${i + 1}.04.2019`, code, `${i + 2}87,74`])];
    page.table([72, 200, 280, 420], [90, 110, 130, 150, 170, 190], rows.map(([date, , sum], i) => [date, i === 0 ? 'Belge No' : '', sum]), { size: 10 });
    [10, 9.7, 10, 10.3].forEach((size, i) => page.text(240 - widthOf(rows[i + 1][1], size) / 2, 124 + i * 20, rows[i + 1][1], { size }));
    const { parsed } = await convertPdf(buildPdf([page]));
    const [table] = tablesOf(parsed);
    for (const row of Array.from(table.rows).slice(1)) assert.equal(row.cells[1].paragraphs[0].alignment, 'center');
});

test('dates that start at one place stay at the left of a cell they nearly fill, though they are not all as wide', async () => {
    const page = new PdfPage();
    const ys = [90, 112, 134, 156, 178, 200];
    page.table([72, 136.7, 300, 420], ys, ys.slice(1).map((_, i) => ['', i === 0 ? 'Açıklama' : 'Dosya gideri', i === 0 ? 'Tutar' : `${i}87,74`]));
    const dates = [['Tarih', 10], ['11.06.2022', 10.8], ['13.10.2019', 10.9], ['04.12.2024', 10.8], ['27.12.2025', 10.9]];
    dates.forEach(([text, size], i) => page.text(i === 0 ? 92 : 77.4, 105 + i * 22, text, { size }));
    const [table] = tablesOf((await convertPdf(buildPdf([page]))).parsed);
    for (const row of Array.from(table.rows).slice(1)) assert.equal(row.cells[0].paragraphs[0].alignment, 'left');
});

test('the colors of a heading of two rows show the columns of a frame, though some cells are as high as both', async () => {
    const page = new PdfPage();
    const fill = (x0, y0, x1, y1) => page.fill(x0, y0, x1, y1, '0.95 0.95 0.95');
    fill(72, 100, 185, 133); fill(185, 100, 410, 116); fill(410, 100, 523, 133); fill(185, 116, 297, 133); fill(297, 116, 410, 133);
    for (const y of [100, 133, 197]) page.line(72, y, 523, y);
    page.line(72, 100, 72, 197).line(523, 100, 523, 197);
    for (const [x, y, text] of [[122, 119, 'Ay'], [258, 111, 'Kira Bedeli (TL)'], [455, 119, 'Fark'], [222, 128, 'Ödenen'], [330, 128, 'Ödenecek']]) page.text(x, y, text, { font: 'B', size: 11 });
    [['Ekim 2015', '841,88', '19.653,85', '554,54'], ['Haziran 2016', '137,48', '29.529,27', '2.432.488,67'], ['Ekim 2018', '27.946,26', '19.482,36', '326.439,34']]
        .forEach((row, i) => row.forEach((text, k) => page.text([78, 191, 303, 416][k], 148 + i * 18, text, { size: 11 })));
    const [table] = tablesOf((await convertPdf(buildPdf([page]))).parsed);
    const row = Array.from(table.rows).find(({ cells }) => /Haziran/.test(JSON.stringify(cells)));
    assert.equal(row.cells.length, 4);
});

test('two tables that share a line keep the columns and rows each of them has', async () => {
    const page = new PdfPage();
    for (const y of [90, 110, 250, 372]) page.line(72, y, 456, y, 1.5);
    const xs = [76, 120, 200, 262, 304, 370];
    ['S.N.', 'Plaka', 'Marka', 'Yıl', 'Km', 'Durum'].forEach((text, k) => page.text(xs[k], 104, text, { font: 'B', size: 10 }));
    for (let i = 0; i < 6; i++) [`${i + 1}`, `34 ABC 0${i}`, 'Örnek A', `20${10 + i}`, `${93 + i}.362`, i % 2 ? 'Hasarsız' : ''].forEach((text, k) => text && page.text(xs[k], 126 + i * 21, text, { size: 10 }));
    [['Ödeme Şekli', 'Taksitle'], ['Cinsi', 'Mesken'], ['Aylık Kira', '379,57 TL'], ['Başlangıç', '08-07-2021'], ['Depozito', '241,94 TL']]
        .forEach(([label, value], i) => page.text(76, 266 + i * 21, label, { font: 'B', size: 10 }).text(230, 266 + i * 21, value, { size: 10 }));
    const [table] = tablesOf((await convertPdf(buildPdf([page]))).parsed);
    const rows = Array.from(table.rows);
    assert.equal(rows.length, 7);
    assert.ok(rows.every(({ cells }) => cells.length === 6), rows.map(({ cells }) => cells.length).join());
});

test('a table ruled under its rows stays one where a cell has text stretched to both edges', async () => {
    const page = new PdfPage();
    for (const y of [90, 112, 200, 288, 362]) page.line(72, y, 523, y, 1);
    [['Madde', 76], ['Mevcut Metin', 130], ['Önerilen Metin', 335]].forEach(([text, x]) => page.text(x, 104, text, { font: 'B', size: 10 }));
    // One line's words spread over the whole cell, as justified text in narrow cells has them
    const spread = (x, y, words) => {
        const gap = (183 - words.reduce((sum, word) => sum + widthOf(word, 10), 0)) / (words.length - 1);
        words.reduce((at, word) => (page.text(at, y, word, { size: 10 }), at + widthOf(word, 10) + gap), x);
    };
    page.text(80, 158, '39', { size: 10 });
    ['Örnek kuruluşu belgeyi önceden haber', 'vererek geri almıştır ve sonra bedeli', 'eksiksiz biçimde taraflara ödemiştir.', 'Karar buna göre verilmiştir.'].forEach((text, i) => {
        if (i !== 1) page.text(130, 130 + i * 13, text, { size: 10 }).text(335, 130 + i * 13, text, { size: 10 });
    });
    spread(130, 143, ['ve', 'tutarı', 'sonradan', 'geri']);
    spread(335, 143, ['bu', 'bedel', 'yönünden', 'süre']);
    [['7', 212], ['13', 300]].forEach(([label, top]) => {
        page.text(80, top + 24, label, { size: 10 });
        ['Deneme kuruluşu belgeyi önceden haber', 'vererek geri almıştır ve sonra bedeli', 'eksiksiz biçimde taraflara ödemiştir.', 'Karar buna göre verilmiştir.'].forEach((text, i) => page.text(130, top + 6 + i * 13, text, { size: 10 }).text(335, top + 6 + i * 13, text, { size: 10 }));
    });
    const tables = tablesOf((await convertPdf(buildPdf([page]))).parsed);
    assert.equal(tables.length, 1);
    assert.equal(tables[0].rows.length, 4);
});

test('in a table ruled under its rows, a cell of many lines set wide apart is one row with the text beside it', async () => {
    // Beside the first of the lines, or the last
    for (const at of [0, 8]) {
        const page = new PdfPage();
        const ys = [90, 114, 138, 162, 340, 364, 388];
        for (const y of ys) page.line(72, y, 523, y, 1);
        const row = (i, label, date, amount) => page.text(76, ys[i] + 16, label, { size: 10 }).text(300, ys[i] + 16, date, { size: 10 }).text(440, ys[i] + 16, amount, { size: 10 });
        ['Açıklama', 'Tarih', 'Tutar'].forEach((text, k) => page.text([76, 300, 440][k], 106, text, { font: 'B', size: 10 }));
        row(1, 'Kira bedeli', '01.02.2024', '1.250,00');
        row(2, 'Aidat', '03.02.2024', '350,00');
        ['Örnek kuruluşu belgeyi önceden', 'haber vererek geri almıştır ve', 'sonra bedeli eksiksiz biçimde', 'taraflara ödemiştir; bu nedenle', 'deneme belgesi yeniden', 'düzenlenmiş ve taraflara', 'gönderilmiştir. Karar buna göre', 'verilmiştir ve bedel bu tarihte', 'iade edilmiştir.']
            .forEach((text, i) => page.text(76, 178 + i * 18.5, text, { size: 10 }));
        page.text(300, 178 + at * 18.5, '05.02.2024', { size: 10 }).text(440, 178 + at * 18.5, '980,00', { size: 10 });
        row(4, 'Elektrik', '07.02.2024', '410,00');
        row(5, 'Su', '09.02.2024', '120,00');
        const tables = tablesOf((await convertPdf(buildPdf([page]))).parsed);
        assert.equal(tables.length, 1);
        assert.equal(tables[0].rows.length, 6);
        assert.match(JSON.stringify(tables[0].rows[3]), /Örnek kuruluşu.*05\.02\.2024/);
    }
});

test('the first line of tables at the top of several pages is theirs, not that of the header far over it', async () => {
    // Pages that begin with a table's rows, with a line only over the first and under the last
    const pages = [4, 5].map((count, n) => {
        const page = new PdfPage().text(72, 28, 'Örnek Hukuk Bürosu', { size: 9 });
        page.line(72, 71, 523, 71, 1).line(72, 78 + count * 36, 523, 78 + count * 36, 1);
        for (let i = 0; i < count; i++) {
            page.text(76, 84 + i * 36, 'Örnek kuruluşu belgeyi', { size: 10 }).text(76, 98 + i * 36, 'taraflara sunmuştur.', { size: 10 });
            page.text(260, 84 + i * 36, `0${i + 1}.0${n + 1}.2024`, { size: 10 }).text(430, 84 + i * 36, `${n + 1}${i}0,00`, { size: 10 });
        }
        page.paragraph(130 + count * 36, 'Yukarıdaki bedeller ödenmemiştir; bu nedenle örnek dosyada ayrıca bir ihtar gönderilmiş ve sonucu beklenmiştir.');
        return page;
    });
    const { parsed } = await convertPdf(buildPdf(pages));
    assert.ok(!JSON.stringify(parsed).includes('____'));
    const rows = tablesOf(parsed).flatMap(table => Array.from(table.rows));
    assert.ok(rows.length >= 2 && rows.every(({ cells }) => cells.length === 3), rows.map(({ cells }) => cells.length).join());
    assert.ok(tablesOf(parsed).every(({ border }) => border !== 'borderNone'));
});

test('the band of color behind a heading is no row of the colored table under it', async () => {
    for (const caption of ['', 'Çizelge 4: Denetim']) {
        const page = new PdfPage();
        const top = caption ? 134 : 118;
        page.fill(72, 100, 523, 116, '0.9 0.9 0.9').text(74, 112, 'Madde 3 - Alacağın Kaynağı', { font: 'B' });
        if (caption) page.text(230, 128, caption, { font: 'B', size: 10 });
        [['Ölçüt', 'Aday A', 'Aday B'], ['Ceza Koşulu', '77', '14'], ['Devir Yasağı', '54', '16'], ['Teminat', '19', '38'], ['Tebligat', '23', '19']].forEach((row, i) => row.forEach((text, k) => {
            const [x0, x1] = [[72, 224], [224.5, 374], [374.5, 523]][k];
            if (i % 2 === 0) page.fill(x0, top + 4 + i * 16, x1, top + 20 + i * 16, i === 0 ? '0.8 0.8 0.8' : '0.95 0.95 0.95');
            page.text(x0 + 5, top + 15 + i * 16, text, { size: 10 });
        }));
        const { parsed } = await convertPdf(buildPdf([page]));
        const [table] = tablesOf(parsed);
        assert.equal(table.rows.length, 5);
        assert.ok(!JSON.stringify(table).includes('Kaynağı') && !JSON.stringify(table).includes('Denetim'));
    }
});

test('in a frame without other lines, each date in the first column starts a row', async () => {
    const target = page();
    const [xs, ys] = [[72, 172, 523], [120, 206]];
    across(target, ys, [72, 523]);
    down(target, [72, 523], ys);
    const rows = [['18-09-2022', ['Örnek kuruluşu belgeyi her ayın ilk haftasında sunmuştur ve sonra', 'geri almıştır.']],
        ['08-02-2023', ['Deneme bedeli ödenmemiştir.', 'Ayrıca bir belge sunulmuştur.']], ['19-12-2016', ['Örnek kişi belgeyi kabul etmiştir.']]];
    let y = 133;
    for (const [date, lines] of rows) {
        target.text(xs[0] + 5, y, date, { size: 11 });
        lines.forEach((line, i) => target.text(xs[1] + 5, y + i * 14, line, { size: 11 }));
        y += lines.length * 14 + 1;
    }
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table).map(text => text.slice(0, 18)), ['18-09-2022 · Örnek', '08-02-2023 · Denem', '19-12-2016 · Örnek']);
});

test('dates of a table going on over the page are aligned as those on the page before, where a heading showed how', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    second.paragraph(200, BODY);
    const center = (target, x, y, text) => target.text(x - widthOf(text, 12) / 2, y, text);
    first.text(72, 60, 'Taksitlerin ödeme tarihleri ile tutarları aşağıdaki çizelgede gösterilmiştir.');
    const draw = (target, top, rows) => {
        const ys = Array.from({ length: rows.length + 1 }, (_, i) => top + i * 20);
        across(target, ys, [72, 272]);
        rows.forEach(([date, amount], i) => center(center(target, 77 + widthOf('Ödeme Tarihi', 12) / 2, ys[i] + 14, date), 222, ys[i] + 14, amount));
    };
    draw(first, 640, [['Ödeme Tarihi', 'Tutar'], ['06.07.2021', '1.250 TL'], ['14.08.2021', '90 TL'], ['28.09.2021', '12.400 TL'], ['04.10.2021', '700 TL'], ['11.11.2021', '6.100 TL']]);
    draw(second, 72, [['12.12.2021', '35 TL'], ['14.01.2022', '1.750 TL']]);
    const tables = tablesOf(await convert([first, second]));
    assert.deepEqual([tables.length, ...Array.from(tables[0].rows, row => blocksOf(row.cells[0])[0].alignment)], [1, ...Array(8).fill('center')]);
});

test('the total under dates in a table with lines only down is a row of its own', async () => {
    const target = page();
    const xs = [72, 152, 330, 410, 522];
    const rows = [['Tarih', 'Açıklama', 'Belge', 'Tutar'], ['15.03.2020', 'Peşin harç', 'C-3925', '1.554,18'], ['16.04.2024', 'Tebligat gideri', 'A-4925', '25.877,81'],
        ['28.05.2024', 'Dosya gideri', 'F-3229', '194,36'], ['', 'TOPLAM', '', '27.626,35']];
    const foot = 120 + rows.length * 17;
    // The first lines down end over the total
    down(down(target, [xs[0], xs[3], xs[4]], [120, foot]), [xs[1], xs[2]], [120, foot - 17]).line(xs[0], foot, xs[4], foot).line(xs[0], 120, xs[4], 120);
    rows.forEach((cells, i) => cells.forEach((text, j) => text && target.text(xs[j] + 5, 132 + i * 17, text)));
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), [...rows.slice(0, -1).map(cells => cells.join(' · ')), 'TOPLAM<3> · 27.626,35']);
});

test('under a line of the page\'s header, the end of a paragraph, a heading and a table\'s title are no row of it', async () => {
    const target = new PdfPage();
    const title = 'Çizelge 2: Taksitler';
    across(target, [34, 112, 128, 191], [70, 552]);
    target.text(71, 53, 'ertelemiştir.').text(71, 78, 'Devir Yasağı', { size: 13 }).text(311 - widthOf(title, 12) / 2, 105, title);
    [['Taksit', 'Vade', 'Tutar'], ['1.', '20.01.2020', '59.883,91 TL'], ['2.', '09.02.2020', '832,50 TL'], ['3.', '28.03.2020', '2.526.041,52 TL'], ['4.', '28.04.2020', '468,33 TL']]
        .forEach((cells, i) => cells.forEach((text, j) => target.text([78, 175, 420][j], 123 + i * 16, text, { size: 11 })));
    target.paragraph(230, BODY);
    const parsed = await convert(target);
    assert.deepEqual(outline(parsed).filter(text => !/^_+$/.test(text)).slice(0, 3), ['ertelemiştir.', 'Devir Yasağı', title]);
    assert.equal(tablesOf(parsed)[0].rows.length, 5);
});

test('under a colored heading without lines, the total further in is a row of its own', async () => {
    const target = page();
    const xs = [72, 225, 331, 437, 552];
    const rows = [['Hizmet Kalemi', 'Miktar', 'Birim Fiyat', 'Tutar'], ['Nakliye işi', '182', '312,69 TL', '5.902,57 TL'], ['Yemek yardımı', '141', '810,40 TL', '515,70 TL'], ['', '', 'Genel Toplam', '6.418,27 TL']];
    xs.slice(1).forEach((x, i) => target.fill(xs[i], 120, x, 136, '0.85 0.89 0.95'));
    rows.forEach((cells, i) => cells.forEach((text, j) => text && target.text(xs[j] + 5, 132 + i * 16, text, { size: 10 })));
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), rows.map(cells => cells.join(' · ')));
});

test('two tables of colored rows with other columns, and text across the page between them, are two', async () => {
    const target = new PdfPage();
    const band = (xs, y, height) => xs.slice(1).forEach((x, i) => target.fill(xs[i], y, x, y + height, '0.95 0.95 0.95'));
    const [two, three] = [[60, 186, 540], [60, 100, 460, 540]];
    band(two, 100, 60);
    band(two, 180, 60);
    ['Birinci Konu', 'İkinci Konu', 'Üçüncü Konu'].forEach((text, i) => {
        target.text(65, [114, 174, 194][i], text, { size: 10 });
        for (let line = 0; line < [4, 1, 4][i]; line++) target.text(191, [114, 174, 194][i] + line * 13, `Örnek belgenin ${i + 1}. konuya ilişkin açıklaması ${line}`, { size: 10 });
    });
    target.paragraph(258, BODY);
    [0, 1, 2].forEach(i => {
        if (i % 2 === 0) band(three, 306 + i * 18, 18);
        target.text(65, 318 + i * 18, String(i + 1), { size: 10 }).text(105, 318 + i * 18, `Deneme maddesi ${i + 1}`, { size: 10 }).text(465, 318 + i * 18, 'Evet', { size: 10 });
    });
    const parsed = await convert(target);
    assert.deepEqual(outline(parsed).filter(text => !text.startsWith('<')).join(' '), BODY);
    assert.equal(tablesOf(parsed).length, 2);
});

test('a heading whose last letter alone wraps in a narrow cell is one word, also where the cell has wider margins than others', async () => {
    const xs = [72, 72 + widthOf('Madd', 13) + 21, 300, 522];
    const target = down(across(page(), [120, 158, 178, 198], [72, 522]), xs, [120, 198]);
    target.text(80, 133, 'Madd', { size: 13 }).text(80, 148, 'e', { size: 13 });
    target.text(xs[1] + 5, 140, 'Mevcut Metin', { size: 13 }).text(305, 140, 'Önerilen Metin', { size: 13 });
    [['1', 'Örnek belge sunulmuştur.', 'Belge kabul edilmiştir.'], ['2', 'Deneme bedeli ödenmiştir.', 'Bedel iade edilmiştir.']].forEach((cells, i) =>
        cells.forEach((text, j) => target.text(xs[j] + 5, 172 + i * 20, text, { size: 13 })));
    const [table] = tablesOf(await convert(target));
    assert.equal(cellText(table.rows[0].cells[0]), 'Madde');
});

test('names of nearly one width that start at one place are at the left, though they end nearly level', async () => {
    const target = page();
    const names = ['Örnek Kişi Adları', 'Deneme Kişi Adla'];
    const [xs, ys] = [[72, 122, 127 + widthOf(names[0], 10) + 5.6, 400], [120, 138, 156, 174]];
    down(across(target, ys, [72, 400]), xs, [120, 174]);
    // As wide as each other but for half a point
    const sizes = [10, 10 * (widthOf(names[0], 10) + 0.5) / widthOf(names[1], 10)];
    const end = 127 + widthOf(names[0], 10);
    target.text(77, 133, 'Sıra', { size: 10 }).right(end, 133, 'Ad', { size: 10 }).text(xs[2] + 5, 133, 'Açıklama', { size: 10 });
    names.forEach((name, i) => target.text(77, 151 + i * 18, String(i + 1), { size: 10 }).text(127, 151 + i * 18, name, { size: sizes[i] }).text(xs[2] + 5, 151 + i * 18, ['Hazır', 'Mazeretli'][i], { size: 10 }));
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(Array.from(table.rows, row => blocksOf(row.cells[1])[0].alignment).slice(1), ['left', 'left']);
});

test('the border of the heading under a table with lines drawn cell by cell is no line of the table', async () => {
    const target = page();
    const xs = [72, 252, 522];
    const rows = [['Adres', 'Örnek Mahallesi No: 2'], ['Kefil', 'Örnek Kişi'], ['Depozito', '19.587,24 TL'], ['Demirbaş', 'Kombi'], ['Ödeme', 'Deneme bedeli banka aracılığıyla ödenir.']];
    rows.forEach(([label, value], i) => {
        target.text(77, 134 + i * 20, label, { size: 10 }).text(257, 134 + i * 20, value, { size: 10 });
        if (i < rows.length - 1) target.line(72, 140 + i * 20, 252, 140 + i * 20).line(252, 140 + i * 20, 522, 140 + i * 20);
    });
    target.text(72, 236, 'Kaynak: dosyadaki belgeler.', { size: 9 }).text(72, 270, 'Özel Şartlar').line(72, 274, 523, 274);
    const parsed = await convert(target);
    const [table] = tablesOf(parsed);
    assert.ok(!viewOf(table).join(' ').includes('Özel'), viewOf(table).join(' / '));
    assert.ok(outline(parsed).includes('Özel Şartlar'));
});

test('a line of a cell stays in its row where the next row is further away', async () => {
    // In a frame, and under a heading alone
    const framed = down(across(page(), [106, 196]), [72, 522], [106, 196]);
    writeCells(framed, [77, 230], [['Adı Soyadı', 'Ali Deneme'], ['Kimlik No', '11111111111'], ['Adresi', 'Örnek Mah. Deneme Sok.|No: 5 Ankara'], ['Telefon', 'yok']], 122, { step: 16, leading: 13, size: 11 });
    assert.deepEqual(flat(tablesOf(await convert(framed))[0]), ['Adı Soyadı · Ali Deneme', 'Kimlik No · 11111111111', 'Adresi · Örnek Mah. Deneme Sok. No: 5 Ankara', 'Telefon · yok']);
    const target = page().line(72, 124, 522, 124);
    writeCells(target, [72, 300], [['Kişi', 'Adres']], 120, { size: 11, font: 'B' });
    writeCells(target, [72, 300], [['Ali Deneme', 'Örnek Mah. Deneme Sok.|No: 5|Ankara'], ['Veli Örnek', 'Örnek Cad.|No: 7|İzmir']], 142, { step: 22, leading: 13, size: 11 });
    assert.deepEqual(flat(tablesOf(await convert(target))[0]), ['Kişi · Adres', 'Ali Deneme · Örnek Mah. Deneme Sok. No: 5 Ankara', 'Veli Örnek · Örnek Cad. No: 7 İzmir']);
});

test('a page\'s header in bold over its line stays the header over tabbed text', async () => {
    const pages = [1, 2, 3].map(no => {
        const target = new PdfPage().text(72, 40, 'Örnek Hukuk Bürosu', { size: 10, font: 'B' }).right(480, 40, 'Dosya Sureti', { size: 10, font: 'B' }).line(72, 46, 523, 46);
        writeCells(target, [72, 330], [[`Tarih 0${no}.02.2024`, `Ankara ${no}`], [`Sayı ${no}`, `Ek ${no}`]], 62, { step: 16, size: 11 });
        target.paragraph(120, `${BODY} ${no}`);
        return target;
    });
    const parsed = await convert(pages);
    assert.equal(tablesOf(parsed).length, 0);
    assert.ok(!outline(parsed).some(text => /Hukuk Bürosu/.test(text)), outline(parsed).join('\n'));
});

test('two tables with only a line under their headings, in the same columns, stay two', async () => {
    const places = [72, 250, 420];
    const [first, second] = [[['Mahkeme', 'Esas', 'Karar'], ['Ankara 1. İş', '2020/1', '2021/5'], ['Ankara 2. İş', '2020/2', '2021/6']], [['Banka', 'Şube', 'Hesap'], ['Örnek Bank', 'Merkez', '111'], ['Deneme Bank', 'Kızılay', '222']]];
    for (const note of [null, 'Aşağıdaki tabloda banka hesapları vardır.']) {
        const target = page();
        [[first, 120], [second, 192]].forEach(([[names, ...rows], y]) => {
            writeCells(target, places, [names], y, { size: 11, font: 'B' });
            target.line(72, y + 4, 522, y + 4);
            writeCells(target, places, rows, y + 18, { step: 16, size: 11 });
        });
        if (note) target.text(72, 174, note, { size: 11 });
        const found = outline(await convert(target)).slice(1, -1);
        assert.deepEqual(found, [`<${rowsOf(first).join(' / ')}>`, ...(note ? [note] : []), `<${rowsOf(second).join(' / ')}>`]);
    }
});

test('lines that part the sections of a page make no table of what stands between them', async () => {
    const labels = [['DAVACI', 'Ayşe Örnek'], ['VEKİLİ', 'Av. Ali Deneme'], ['DAVALI', 'Veli Örnek']];
    const signers = [['Davacı Vekili', 'Davalı Vekili', 'Tanık'], ['Ali Deneme', 'Ece Deneme', 'Can Örnek'], ['01.02.2024', 'İmza', 'İmza']];
    for (const [rows, places] of [[labels, [72, 200]], [signers, [72, 230, 400]]]) {
        const target = across(page(), [150, 206]);
        writeCells(target, places, rows, 166, { step: 16, size: 11 });
        const parsed = await convert(target);
        assert.equal(tablesOf(parsed).length, 0);
        for (const row of rows) assert.ok(outline(parsed).includes(row.join('→')), outline(parsed).join('\n'));
    }
    // Under them or over them, columns of prose are read one after the other
    const target = across(page(), [150, 300]);
    writeCells(target, [72, 200], labels.slice(0, 2), 164, { step: 14, size: 10 });
    const texts = ['Kira bedelleri aylardır ödenmemiş, davalıya gönderilen ihtar sonuçsuz kalmış ve kiralanan bugüne kadar boşaltılmamıştır. Alacak belgelerle sabittir.',
        'Ödemeler elden yapılmış, davacı bunları kabul ederek makbuz vermemiştir. Tahliye istemi haksız olup davanın reddi gerekir. Tanıklarımız dinlenmelidir.'];
    texts.forEach((text, i) => target.paragraph(202, text, { left: 72 + i * 230, right: 292 + i * 230, size: 10, leading: 13, justify: true }));
    const found = outline(await convert(target)).join('\n').replace(/\s+/g, ' ');
    for (const text of texts) assert.ok(found.includes(text), found);
});

test('names to sign under after columns of prose under a line leave these whole', async () => {
    const texts = ['Kira bedelleri aylardır ödenmemiş, davalıya gönderilen ihtar sonuçsuz kalmış ve kiralanan bugüne kadar boşaltılmamıştır. Alacak belgelerle sabittir.',
        'Ödemeler elden yapılmış, davacı bunları kabul ederek makbuz vermemiştir. Tahliye istemi haksız olup davanın reddi gerekir. Tanıklarımız dinlenmelidir.'];
    const target = page().line(72, 154, 522, 154);
    writeCells(target, [72, 300], [['DAVACI', 'DAVALI']], 150, { size: 10, font: 'B' });
    texts.forEach((text, i) => target.paragraph(168, text, { left: 72 + i * 228, right: 290 + i * 228, size: 10, leading: 13 }));
    for (const x of [72, 220, 400]) target.line(x, 250, x + 100, 250);
    writeCells(target, [72, 220, 400], [['01.02.2024', '01.02.2024', 'İmza'], ['Ali Deneme', 'Ece Deneme', 'Can Örnek'], ['Davacı Vekili', 'Davalı', 'Tanık']], 262, { step: 13, size: 10 });
    const found = outline(await convert(target)).join('\n').replace(/\s+/g, ' ');
    for (const text of texts) assert.ok(found.includes(text), found);
});

test('a frame around nothing, or around room for a picture, is read', async () => {
    const parsed = await convert(down(across(page(), [150, 206]), [72, 522], [150, 206]));
    assert.equal(outline(parsed).filter(text => text === BODY).length, 2);
});

test('the rows of a table are kept where the next page has another with the same heading', async () => {
    const rows = [['Kira bedelleri aylardır ödenmemiş olup|alacak sabittir.', 'Ödemeler elden yapılmış ve davacı bunları|kabul ederek makbuz vermemiştir. Tahliye|istemi haksızdır.'],
        ['Davalıya gönderilen ihtar sonuçsuz kalmış ve|kiralanan bugüne kadar boşaltılmamıştır.|Alacak belgelerle sabit olup kabulü|gerekir.', 'İhtar tebliğ edilmemiş olup temerrüt şartı|gerçekleşmemiştir. Tanıklar dinlenmelidir.'],
        ['Kiralanan onarım gerektirecek biçimde|kullanılmış, bedeli ödenmemiştir.', 'Onarım bedeli kiraya verene aittir ve bu yönde|bir anlaşma yoktur.']];
    const written = own => {
        const target = page({ after: 0 }).fill(72, 120, 522, 133, '0.85 0.9 0.95').line(72, 120, 522, 120);
        writeCells(target, [76, 317], [['İddia', 'Yanıt']], 130, { font: 'B' });
        const end = writeCells(target, [76, 317], own, 143, { step: 12.5, leading: 10.4 });
        return target.line(72, end - 8, 522, end - 8);
    };
    const parsed = await convert([written(rows), written([rows[2], rows[0], rows[1]])]);
    const tables = Array.from(parsed.elements).filter(({ type }) => type === 'table');
    assert.deepEqual(tables.map(({ rows }) => rows.length), [4, 4]);
});

test('a name in the middle over texts at the left of a colored column makes no column of its own', async () => {
    const target = page().line(72, 120, 522, 120).line(72, 218, 522, 218);
    const xs = [72, 184, 297, 410, 522];
    xs.slice(1).forEach((x, i) => { for (const y of [120, 158, 182, 206]) target.fill(xs[i], y, x, y === 120 ? 146 : y + 12, y === 120 ? '0.8 0.85 0.9' : '0.9 0.95 1'); });
    target.text(120, 136, 'Ay', { size: 9, font: 'B' }).text(265, 130, 'Kira Bedeli (TL)', { size: 9, font: 'B' }).text(456, 136, 'Fark', { size: 9, font: 'B' })
        .text(225, 142, 'Ödenen', { size: 9, font: 'B' }).text(356, 142, 'Ödenecek', { size: 9, font: 'B' });
    const rows = [['Nisan 2015', '793.550,67', '10.803,07', '26.343,99'], ['Mayıs 2017', '44.177,96', '415.410,06', '388,03'], ['Mart 2020', '540,53', '541,92', '36.934,55'],
        ['Ekim 2021', '510,29', '22.103,54', '404.641,47'], ['Mart 2022', '888.964,36', '698.671,63', '961,35'], ['Eylül 2023', '998,36', '781,83', '444,71']];
    writeCells(target, xs.map(x => x + 4), rows, 155, { step: 12, size: 9 });
    const [table] = Array.from((await convert(target)).elements).filter(({ type }) => type === 'table');
    assert.equal(table.columnWidths ? table.columnWidths.length : viewOf(table).at(-1).split(' · ').length, 4);
    assert.ok(rows.every(row => viewOf(table).includes(row.join(' · '))), viewOf(table).join('\n'));
});

test('a paragraph between a page header\'s line and a table of that width stays out of the table', async () => {
    const target = new PdfPage().text(260, 50, 'ÖRNEK BAROSU', { size: 7 }).line(72, 54, 522, 54).text(72, 170, '6.2.', { size: 10 }).text(110, 170, 'Ölçüm sonuçları süresinde teslim edilmiştir.', { size: 10 });
    [180, 198, 216, 234, 252].forEach(y => target.line(72, y, 522, y));
    for (const y of [180, 198, 216, 234]) target.fill(72, y, 196, y + 18, '0.9 0.9 0.9');
    writeCells(target, [76, 200], [['Ödeme Şekli', 'Banka havalesi'], ['Kiracının Adresi', 'Deneme Mahallesi'], ['Kira Başlangıcı', '01.02.2014'], ['Aylık Kira', '45.846,32 TL']], 192);
    const [table] = Array.from((await convert(target)).elements).filter(({ type }) => type === 'table');
    assert.equal(viewOf(table)[0], 'Ödeme Şekli · Banka havalesi');
    assert.equal(table.rows.length, 4);
});

test('the last lines of columns of prose over a line are no heading of the labels under it', async () => {
    const target = new PdfPage().line(85, 476, 510, 476);
    target.paragraph(80, `${BODY} ${BODY} ${BODY}`, { left: 85, right: 510, size: 10 });
    [['Ankara', 366, 'Ece Misal'], ['Tarih: 01.02.2024', 367, 'Veli Deneme'], ['Sayı: 46', 335, 'Can Deneme']].forEach(([left, x, right], i) => target.text(85, 329 + i * 14.3, left, { size: 10 }).text(x, 329 + i * 14.3, right, { size: 10 }));
    // Justified: where the spaces of a few lines come to stand one under the other, they look like columns
    const columns = [[['Ücret 85 ödeme 120 dosya 154 vekil. 189 İtiraz 229 talep 269'], ['dosya 85 madde 121 kanun 156 işçi 192 davacı 222 itiraz 263'], ['taraf 85 ihtar. 121 Delil 162 madde 197 madde 233 rapor 269'],
        ['bilirkişi 85 kira 142 işçi 171 belge. 200 Kira 240 delil 269'], ['itiraz 85 rapor 121 sözleşme. 151']],
    [['Dosya 311 süre 346 rapor 376 madde 412 taraf 447 madde 483'], ['dosya 311 itiraz 347 ödeme. 389 Vekil 430 tazminat 466'], ['madde 311 delil 350 sözleşme 389 ücret 444 vekil 483'],
        ['bilirkişi. 311 Ücret 369 noter 400 tanık 430 bilirkişi 461'], ['beyan 311 tebliğ 344 fesih 383 itiraz 416 tanık 455 kira 488'], ['rapor 311 fesih 343 dosya 375 fesih. 407 Taraf 445 bordro 477'], ['belge 311 sözleşme 341 madde 388 talep 418 322. 449']]];
    const read = columns.map(lines => lines.map(([line], i) => {
        const pairs = Array.from(line.matchAll(/(\S+) (\d+)(?: |$)/g));
        for (const [, word, x] of pairs) target.text(Number(x), 377 + i * 14.3, word, { size: 10 });
        return pairs.map(([, word]) => word).join(' ');
    }).join(' '));
    writeCells(target, [85, 198], [['Davacı', ': Ece Misal'], ['Vekili', ': Ece Deneme'], ['Davalı', ': Ali Misal']], 494, { step: 16, size: 10 });
    const found = outline(await convert(target)).join('\n').replace(/\s+/g, ' ');
    for (const text of read) assert.ok(found.includes(text), found);
});

test('columns of prose between lines are read one after the other also under a signature', async () => {
    const columns = [['Tazminat itiraz süre bordro. Fesih madde', 'delil fesih bordro davacı kanun ihtar kira', 'davacı ihtar davalı alacak. Bilirkişi noter', 'davalı davacı kira süre madde belge madde', 'işçi. Taraf tanık bordro davalı bordro madde', 'vekil ödeme belge ihtar tanık işçi belge', 'noter. Delil itiraz karar davacı tazminat', 'beyan rapor süre tanık.'],
        ['Talep karar taraf taraf davalı davacı. Alacak', 'tebliğ taraf vekil sözleşme sözleşme delil', 'ücret kanun. Bilirkişi davacı beyan işçi alacak', 'belge.']];
    const target = page({ after: 0 });
    [436, 491, 657].forEach(y => target.line(72, y, 523, y));
    writeCells(target, [72, 390], [['Sayı: 49', 'Can Misal'], ['Ankara', 'Naz Deneme']], 414, { step: 14 });
    writeCells(target, [83, 346], [['01.02.2024', 'İmza'], ['Ece Misal', 'Can Misal'], ['Davacı Vekili', 'Davalı']], 450, { step: 14 });
    target.text(72, 506, 'DAVACI', { size: 10, font: 'B' }).text(299, 506, 'DAVALI', { size: 10, font: 'B' });
    columns.forEach((lines, k) => lines.forEach((line, i) => target.text(72 + k * 227, 521 + i * 13, line, { size: 10 })));
    target.text(72, 632, 'Adresi:', { size: 10 }).text(72, 650, 'VEKİL SÜRE KARAR', { size: 10, font: 'B' });
    const found = outline(await convert(target)).join('\n').replace(/\s+/g, ' ');
    for (const lines of columns) assert.ok(found.includes(lines.join(' ')), found);
});

test('the last rows of a label stay in the table where only shorter lines part them', async () => {
    const target = page().line(72, 120, 522, 120).line(72, 160, 522, 160).line(72, 200, 522, 200);
    [140, 180, 220, 240].forEach(y => target.line(172, y, 522, y));
    writeCells(target, [76, 176, 400], [['Taraf', 'Delil', 'Durumu']], 114, { font: 'B' });
    target.text(76, 143, 'Davacı', { size: 10 }).text(76, 183, 'Davalı', { size: 10 }).text(76, 233, 'Müdahil', { size: 10 });
    const rows = [['Bilirkişi raporu', 'Celp edilecek'], ['Veraset ilamı', 'Sunuldu'], ['İmza sirküleri', 'Bekleniyor'], ['Banka dekontu', 'Celp edilecek'], ['Tapu kaydı', 'Bekleniyor'], ['Keşif tutanağı', 'Celp edilecek'], ['Kira sözleşmesi', 'Sunuldu']];
    writeCells(target, [176, 400], rows, 133, { step: 20 });
    const parsed = await convert(target);
    const texts = tablesOf(parsed).flatMap(viewOf);
    for (const row of rows) assert.ok(texts.some(text => text.includes(row.join(' · '))), texts.join('\n'));
    assert.ok(!outline(parsed).join('').includes('__'));
});

test('blanks to sign on over names are no heading of a table', async () => {
    const target = page().line(72, 160, 522, 160).line(95, 160.2, 195, 160.2).line(330, 160.2, 430, 160.2);
    writeCells(target, [95, 330], [['Davacı Vekili', 'Davalı'], ['Ali Deneme', 'Veli Örnek'], ['01.02.2024', '01.02.2024']], 174, { step: 14, size: 11 });
    assert.equal(tablesOf(await convert(target)).length, 0);
});

test('texts in cells are aligned as they stand there, whatever stands over them and whether lines are drawn between the columns', async () => {
    const xs = [72, 122, 232, 372, 522];
    const values = [['1', '18.01.2024', '47.536,32', '43.628,19'], ['2', '18.02.2024', '920,94', '388,68'], ['3', '03.03.2024', '1.232.070,75', '1.616.125,71']];
    const rows = [['No', 'Vade Tarihi', 'Ödenecek Tutar', 'Bakiye'], ...values];
    for (const how of [['cccc', 'cccc'], ['cccc', 'llrr'], ['llll', 'ccrr'], ['llll', 'llll'], ['cccc', 'clcr']]) {
        // (Dates all as wide under a heading that isn't centered show nothing by themselves)
        for (const isRuled of how[1] === 'ccrr' ? [true] : [true, false]) {
            const target = across(set(page(), xs, 120, rows, how), levels(4));
            if (isRuled) down(target, xs, [120, 192]);
            const [table] = tablesOf(await convert(target));
            assert.deepEqual(viewOf(table), rows.map(row => row.join(' · ')), `${how} ${isRuled}`);
            assert.deepEqual(alignedOf(table), [how[0], how[1], how[1], how[1]], `${how} ${isRuled}`);
        }
    }
});

test('dates that nearly fill their cells are at the left where they begin at the margin', async () => {
    const xs = [72, 145, 372, 522];
    const rows = [['Tarih', 'Açıklama', 'Tutar'], ['28.06.2019', 'Keşif harcı', '1.250,00'], ['27.01.2023', 'Tebligat gideri', '350,00'], ['05.06.2024', 'Posta', '75,50']];
    const target = down(across(set(page(), xs, 120, rows, ['ccc', 'llr'], 5.4), levels(4)), xs, [120, 192]);
    assert.deepEqual(alignedOf(tablesOf(await convert(target))[0]), ['ccc', 'llr', 'llr', 'llr']);
});

test('the columns of a table with lines only across part where its texts\' alignment puts their edges', async () => {
    const xs = [72, 132, 252, 402, 522];
    const rows = [['No', 'Vade', 'Ödenecek', 'Kalan'], ['1', '18.01.2024', '7.536,32', '43.628,19'], ['2', '3 Mart', '920,94', '388,68'], ['3', '03.03.2024', '32.070,75', '1.616.125,71']];
    const [table] = tablesOf(await convert(across(set(page(), xs, 120, rows, ['cccc']), levels(4))));
    assert.deepEqual(Array.from(table.columnWidths, Math.round), [60, 120, 150, 120]);
});

test('one letter of a word broken in a narrow cell belongs to it where nothing shows the cells\' margins', async () => {
    const xs = [72, 122, 232, 372];
    const target = page();
    down([120, 150, 168, 186].reduce((own, y) => own.line(72, y, 372, y), target), xs, [120, 186]);
    ALIGNED.c(target, xs, 132, 'Taksi', { font: 'B' });
    ALIGNED.c(target, xs, 146, 't', { font: 'B' });
    [['', 'Vade', 'Tutar'], ['1', '18.01.2024', '7.536,32'], ['2', '18.02.2024', '920,94']].forEach((cells, i) => cells.forEach((text, j) => {
        if (text) ALIGNED.c(target, [xs[j], xs[j + 1]], [132, 163, 181][i], text);
    }));
    assert.equal(viewOf(tablesOf(await convert(target))[0])[0], 'Taksit · Vade · Tutar');
});

// ---- Headings in two levels and rows over several columns --------------------------------------

test('a heading over several columns stays over them in a table with lines only across', async () => {
    const xs = [72, 172, 262, 352, 442, 522];
    const body = [['Ocak 2024', '50,24', '82.091,33', '17.594,46', '932,68'], ['Şubat 2024', '798,11', '482,42', '921,89', '52.602,98'], ['Mart 2024', '1.250,00', '75,00', '12.300,00', '8,50']];
    for (const [isRuled, isMiddle] of [[true, true], [true, false], [false, true]]) {
        const target = page();
        [120, 156, 174, 192, 210].forEach(y => target.line(72, y, 522, y));
        if (isRuled) target.line(172, 138, 522, 138);
        ALIGNED.c(target, [72, 172], isMiddle ? 142 : 133, 'Dönem', { font: 'B' });
        ALIGNED.c(target, [172, 352], 133, 'Ödenen', { font: 'B' });
        ALIGNED.c(target, [352, 522], 133, 'Ödenmesi Gereken', { font: 'B' });
        ['Asıl', 'Ek', 'Asıl', 'Ek'].forEach((text, i) => ALIGNED.c(target, [xs[i + 1], xs[i + 2]], 151, text, { font: 'B' }));
        body.forEach((cells, i) => cells.forEach((text, j) => ALIGNED[j === 0 ? 'l' : 'r'](target, [xs[j], xs[j + 1]], 169 + i * 18, text, {}, 5.4)));
        const [table] = tablesOf(await convert(target));
        assert.deepEqual(viewOf(table), ['Dönem · Ödenen<2> · Ödenmesi Gereken<2>', '^ · Asıl · Ek · Asıl · Ek', ...body.map(row => row.join(' · '))], `${isRuled} ${isMiddle}`);
    }
});

test('a row of one cell over all columns is part of a table without lines at its sides', async () => {
    const xs = [72, 122, 422, 522];
    const target = across(page(), levels(6));
    down(target, xs.slice(1, 3), [120, 138]);
    down(target, xs.slice(1, 3), [156, 192]);
    down(target, xs.slice(1, 3), [210, 228]);
    const rows = [['No', 'Tanımı', 'Bitiş'], ['A. Denetim Hakkı'], ['1', 'İrsaliye', '22.03.2024'], ['2', 'Araç kira formu', '27.06.2022'], ['B. Ceza Koşulu'], ['3', 'Sözleşme', '19.07.2020']];
    rows.forEach((cells, i) => cells.forEach((text, j) => target.text(xs[j] + 5, 133 + i * 18, text)));
    const tables = tablesOf(await convert(target));
    assert.deepEqual(tables.map(viewOf), [rows.map(row => (row.length === 1 ? `${row[0]}<3>` : row.join(' · ')))]);
});

test('a first column merged over several rows stays in a table without lines at its sides', async () => {
    const xs = [72, 172, 422, 522];
    const target = page();
    [120, 138, 192, 246].forEach(y => target.line(72, y, 522, y));
    [156, 174, 210, 228].forEach(y => target.line(172, y, 522, y));
    down(target, xs.slice(1, 3), [120, 246]);
    const rows = [['Taraf', 'Delil', 'Durum'], ['', 'Banka dekontu', 'Sunuldu'], ['Davacı', 'Kira sözleşmesi', 'Bekleniyor'], ['', 'Tapu senedi', 'Sunuldu'], ['', 'Keşif tutanağı', 'Sunuldu'], ['Davalı', 'Fatura', 'Bekleniyor'], ['', 'Yazışmalar', 'Sunuldu']];
    write(target, xs, levels(6), rows);
    assert.deepEqual(viewOf(tablesOf(await convert(target))[0]), ['Taraf · Delil · Durum', 'Davacı · Banka dekontu · Sunuldu', '^ · Kira sözleşmesi · Bekleniyor', '^ · Tapu senedi · Sunuldu',
        'Davalı · Keşif tutanağı · Sunuldu', '^ · Fatura · Bekleniyor', '^ · Yazışmalar · Sunuldu']);
});

test('the word before a total that ends beside the next column\'s heading joins no columns', async () => {
    const xs = [72, 152, 332, 422, 522];
    const target = across(page(), levels(5));
    const rows = [['Tarih', 'Açıklama', 'Belge', 'Tutar'], ['28.06.2019', 'Keşif harcı', 'A-2386', '1.250,00'], ['27.01.2023', 'Tebligat', 'B-1130', '350,00'], ['05.06.2024', 'Posta', 'C-0007', '75,50']];
    set(target, xs, 120, rows, ['llll', 'llcr'], 2.5);
    target.right(419.5, 205, 'TOPLAM').right(519.5, 205, '1.675,50');
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table).slice(0, 4), rows.map(row => row.join(' · ')));
    assert.match(viewOf(table)[4], /TOPLAM.* · 1\.675,50$/);
});

test('a new sentence of a row the page\'s end cuts goes back to it where every other row has a label', async () => {
    const xs = [72, 172, 522];
    const [first, second] = [new PdfPage(), new PdfPage()];
    const labels = ['Bir', 'İki', 'Üç', 'Dört'];
    first.table(xs, [700, 720, 740, 760], labels.slice(0, 3).map(label => [label, `${label} numaralı talebe verilen cevap şudur.`]));
    second.table(xs, [72, 92, 112], [['', 'Bu konuda ayrıca keşif yapılması da istenmiştir.'], ['Dört', 'Dört numaralı talebe verilen cevap budur.']]);
    second.paragraph(200, BODY);
    const [table] = tablesOf(await convert([first, second]));
    assert.equal(table.rows.length, 4);
    assert.match(viewOf(table)[2], /^Üç · .*cevap şudur\..*Bu konuda ayrıca keşif/);
});

test('a label and the text over it that end near each other by chance are aligned by the edges their column has', async () => {
    const xs = [72, 172, 372, 522];
    // As wide as to end where the centered heading ends
    const rows = [['Taraf', 'Delil', 'Durumu'], ['Davalıları', 'Trafik kazası raporu', 'Celp edilecek'], ['', 'Bilirkişi raporu', 'Sunuldu'], ['Vekil', 'Tapu senedi', 'Bekleniyor'], ['', 'Fatura', 'Sunuldu']];
    const target = page();
    [120, 138, 174, 210].forEach(y => target.line(72, y, 522, y));
    [156, 192].forEach(y => target.line(172, y, 522, y));
    set(target, xs, 120, rows, ['ccc', 'lll', 'lll', 'cll', 'lll'], 5.4);
    const [table] = tablesOf(await convert(target));
    const firsts = Array.from(table.rows, row => row.cells[0]).filter(cell => !cell.vMergeContinue);
    assert.deepEqual(firsts.map(cell => `${cellText(cell)} ${letterOf(blocksOf(cell)[0])}`), ['Taraf c', 'Davalıları l', 'Vekil c']);
});

test('a sentence goes on in its cell where a column nobody drew ended its lines early', async () => {
    const target = page();
    [120, 138, 174, 210].forEach(y => target.line(72, y, 522, y));
    down(target, [72, 122, 522], [120, 210]);
    target.text(77, 133, 'No').text(127, 133, 'Soru');
    [['1', 'Noter kâtibi bozuk kombiyi gerekli özeni', 'göstererek onarmış ve teslim etmiş midir?'], ['2', 'Taşeron firma arsa payını belge yetkilisi', 'olmadan devretmiş ve bildirmiş midir?']]
        .forEach(([number, ...lines], i) => lines.reduce((own, text, k) => own.text(127, 151 + i * 36 + k * 14, text), target.text(77, 151 + i * 36, number)));
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table).slice(1), ['1 · Noter kâtibi bozuk kombiyi gerekli özeni göstererek onarmış ve teslim etmiş midir?', '2 · Taşeron firma arsa payını belge yetkilisi olmadan devretmiş ve bildirmiş midir?']);
});

test('items in a cell, one under the other in small letters, stay apart', async () => {
    const lists = [['kıdem tazminatı', 'fazla mesai ile yıllık izin ücreti alacağı', 'hafta tatili ücreti', 'ihbar tazminatı'], ['fazla mesai ücreti', 'yıllık izin ücreti', 'hafta tatili ücreti'], ['tanık', 'keşif', 'yemin']];
    const draw = (target, items) => items.reduce((own, text, k) => own.text(182, 115 + k * 14, text), target.text(77, 115, 'Talepler').text(77, 175, 'Ekler').text(182, 175, 'vekâletname'));
    for (const items of lists) {
        const drawn = page().table([72, 177, 522], [100, 162, 180], []);
        const open = across(page(), [100, 162, 180]);
        for (const target of [drawn, open]) {
            const [table] = tablesOf(await convert(draw(target, items)));
            assert.deepEqual(blocksOf(table.rows[0].cells[1]).map(textOf).filter(Boolean), items);
        }
    }
});

test('a heading too wide for its cell hides the wide margins of none of the others', async () => {
    const [no, km] = [widthOf('1', 12), widthOf('223.472', 12)];
    // (The longest number has little more room at its left than at its right)
    const xs = [72, 72 + 17 + widthOf('S.N.', 12) - 4, 262 - 8.5 - km - 10.5, 262, 400];
    const target = page().table(xs, levels(4), []);
    [['S.N.', 'Plaka', 'Km', 'Durum'], ['1', '13 BB 129', '18.046', 'Faal'], ['2', '19 AD 8', '223.472', 'Onarımda'], ['3', '61 CC 52', '1.245', 'Kusurlu']].forEach((row, i) => {
        const y = 133 + i * 18;
        target.text(i === 0 ? 80.5 : (72 + xs[1] - no) / 2, y, row[0]).text(xs[1] + 8.5, y, row[1]).text(xs[3] + 8.5, y, row[3]);
        if (i === 0) target.text(xs[2] + 8.5, y, row[2]);
        else target.text(253.5 - widthOf(row[2], 12), y, row[2]);
    });
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(alignedOf(table), ['llll', 'clrl', 'clrl', 'clrl']);
});

test('codes nearly as wide in the middle of their cells are centered though they end where the heading does', async () => {
    const width = size => widthOf('C-5060', size);
    // The heading at the left margin ends where the code of middle size does
    const middle = 180 + widthOf('Belge No', 12) - width(12.5) / 2;
    const xs = [72, 172, middle * 2 - 172, 522];
    const target = page().table(xs, levels(4), []);
    [['Tarih', 'Belge No', 'Tutar'], ['19.02.2024', 12, '1.764,34'], ['24.04.2022', 12.5, '45,24'], ['16.01.2024', 13, '3.080,25']].forEach(([date, code, amount], i) => {
        const y = 133 + i * 18;
        target.text(80, y, date).right(514, y, amount);
        if (i === 0) target.text(180, y, code);
        else target.text(middle - width(code) / 2 - (i - 2) * 0.2, y, 'C-5060', { size: code });
    });
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(alignedOf(table).slice(1).map(row => row[1]).join(''), 'ccc');
});

test('amounts that fill their cells are at the right as the shorter ones, though they begin where the heading does', async () => {
    const amounts = ['3.822.517,90', '24.544,10', '8.639.223,37', '6.370.103,12', '39.810,32', '6.981.055,66', '497,36'];
    const first = 77.5 + widthOf('Nisan 2010', 12) + 4.3;
    const xs = [72, first, first + 6 + widthOf(amounts[0], 12) + 4.9, 522];
    const target = page().table(xs, levels(8), []);
    target.text(77.5, 133, 'Dönem').text(first + 6, 133, 'Asıl').text(xs[2] + 5.5, 133, 'Not');
    // (Rounding leaves the shorter ones a point further from the edge)
    amounts.forEach((amount, i) => target.text(77.5, 151 + i * 18, `Nisan ${2010 + i}`).right(xs[2] - (amount.length > 10 ? 4.9 : 6.1), 151 + i * 18, amount).text(xs[2] + 5.5, 151 + i * 18, 'Yok'));
    const [table] = tablesOf(await convert(target));
    assert.equal(alignedOf(table).slice(1).map(row => row[1]).join(''), 'rrrrrrr');
});

test('a title nearer to the table\'s side than the cells\' texts gets no negative indent', async () => {
    const rows = [['Gelir', 'Tutar'], ['Kira', '5.000'], ['Maaş', '15.000'], ['B. Giderler'], ['Elektrik', '500'], ['Su', '150']];
    const target = across(page(), levels(6), [72, 522]);
    rows.forEach(([name, amount], i) => {
        target.text(amount ? 77 : 72, 133 + i * 18, name);
        if (amount) target.text(517 - widthOf(amount, 12), 133 + i * 18, amount);
    });
    const [table] = tablesOf(await convert(target));
    assert.ok(table.rows.flatMap(({ cells }) => cells.flatMap(blocksOf)).every(({ firstLineIndent = 0, leftIndent = 0 }) => firstLineIndent + leftIndent >= 0));
});

test('a table with lines only across goes on over the page though its pages\' texts put its undrawn edge a little apart', async () => {
    const texts = [['Kiracı teslim tutanağını imzalamıştır', 'Kiraya veren bunu inkâr etmektedir', 'Depozito iade edilmemiştir'], ['Aidat borcu ödenmemiştir', 'Site yönetimi ihtar göndermiştir', 'Sayaç okunmamıştır']];
    const pages = [0, 1].map(i => {
        const target = new PdfPage();
        const top = i === 0 ? 700 : 72;
        for (let row = 0; row < 4; row++) target.line(72 - i * 2, top + row * 22, 522, top + row * 22);
        // (The first page's right column starts further in than the second one's)
        const at = 300 + (1 - i) * 7;
        target.text(145, top + 15, 'DAVACI', { font: 'B' }).text(at + 80, top + 15, 'DAVALI', { font: 'B' });
        for (const row of [1, 2]) target.text(77, top + row * 22 + 15, texts[i][row - 1], { size: 11 }).text(at, top + row * 22 + 15, texts[1 - i][row], { size: 11 });
        return target;
    });
    pages[1].paragraph(300, BODY);
    const tables = tablesOf(await convert(pages));
    assert.equal(tables.length, 1);
    assert.deepEqual(viewOf(tables[0]).map(row => row.split(' ')[0]), ['DAVACI', 'Kiracı', 'Kiraya', 'Aidat', 'Site']);
    assert.ok(tables[0].rows.every(({ cells }) => cells.length === 2));
});

test('an edge nobody drew stands where more texts put it', async () => {
    // The dates end near their heading's end by chance
    const rows = [['Tarih', 'Açıklama', 'Tutar'], ['25.03.2024', 'Bilirkişi ücreti', '24.151,21'], ['23.09.2022', 'Tedavi gideri', '1.485.145,33'], ['06.04.2025', 'Posta', '923.174,52']];
    const target = across(page(), levels(4), [72, 522]);
    rows.forEach(([date, text, sum], i) => {
        const y = 133 + i * 18;
        if (i === 0) target.text(107.4, y, date, { font: 'B' });
        else target.text(77.4, y, date);
        ALIGNED[i === 0 ? 'c' : 'l'](target, [172, 372], y, text, {}, 5.4);
        ALIGNED.c(target, [372, 522], y, sum);
    });
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(Array.from(table.columnWidths, Math.round), [100, 200, 150]);
});

test('a table goes on in the next column of text, and on a page with its margins the other way round', async () => {
    const rows = Array.from({ length: 12 }, (_, i) => [`${i + 1}.`, `${10 + i}.03.2024`, `${i + 1}.250,00`]);
    const heading = ['Taksit', 'Vade', 'Tutar'];
    const edges = [0, 50, 130, 210];
    const viewed = [heading, ...rows].map(row => row.join(' · '));
    const text = name => Array.from({ length: 60 }, (_, i) => `${name}${i}`).join(' ');
    // In the columns of a page
    const target = new PdfPage();
    target.paragraph(90, `${text('davacının')} ${text('beyanı')} sona erer.`, { left: 72, right: 282, size: 11, leading: 15 });
    const foot = 770;
    const first = 2;
    const draw = (own, left, top, some) => own.table(edges.map(x => left + x), Array.from({ length: some.length + 1 }, (_, i) => top + i * 18), some, { size: 10 });
    draw(target, 72, foot - (first + 1) * 18, [heading, ...rows.slice(0, first)]);
    draw(target, 313, 78, [heading, ...rows.slice(first)]);
    target.paragraph(78 + (rows.length - first + 2) * 18, `${text('davalının')} son bulur.`, { left: 313, right: 523, size: 11, leading: 15 });
    const columns = tablesOf(await convert(target));
    assert.deepEqual(columns.map(viewOf), [viewed]);
    // On two sheets bound at one side
    const sheet = (left, some, top) => {
        const own = new PdfPage();
        own.paragraph(top ? 400 : 90, `${BODY} ${BODY} ${BODY} ${BODY}`, { left, right: left + 420 });
        draw(own, left, top ? 72 : 770 - some.length * 18, some);
        return own;
    };
    const bound = tablesOf(await convert([sheet(100, [heading, ...rows.slice(0, 6)], false), sheet(72, [heading, ...rows.slice(6)], true)]));
    assert.deepEqual(bound.map(viewOf), [viewed]);
});

test('an amount at the end of its cell and the text at the start of the next stay in their cells, however close', async () => {
    const xs = [72, 152, 222, 372];
    const rows = [['Plaka', 'Km', 'Durum'], ['41 CDB 398', '77.854', 'Kusurlu'], ['54 ECC 921', '26.303', 'Onarımda'], ['43 CBD 694', '140.754', 'Kusurlu'], ['39 CCE 116', '8.594', 'Hasarsız'], ['24 EAB 359', '150.509', 'Kusurlu']];
    const target = across(page(), levels(6), [72, 372]);
    set(target, xs, 120, rows, ['ccc', 'lrl'], 2.7);
    assert.deepEqual(viewOf(tablesOf(await convert(target))[0]), rows.map(row => row.join(' · ')));
});

test('a sentence the page\'s end cuts before a capital goes back to its cell where the other cells of the row are done', async () => {
    const xs = [72, 297, 522];
    const [first, second] = [new PdfPage(), new PdfPage()];
    first.table(xs, [690, 708, 762], [['İddia', 'Yanıt']]);
    ['Kefil hisse devrini yalnızca iş saatleri', 'dışında onarmış ve bunu 4967 sayılı'].forEach((text, i) => first.text(77, 722 + i * 14, text));
    ['Hak kaybı doğmuştur.'].forEach(text => first.text(302, 722, text));
    second.table(xs, [72, 104, 122], [[], ['Belediye arsa payını düzeltmiştir.', 'Bu husus kabul edilmiştir.']]);
    second.text(77, 86, 'Kanunun 159. maddesinin ilk fıkrasına dayandırmıştır.');
    second.paragraph(200, BODY);
    const [table] = tablesOf(await convert([first, second]));
    assert.deepEqual(viewOf(table).slice(1), ['Kefil hisse devrini yalnızca iş saatleri dışında onarmış ve bunu 4967 sayılı Kanunun 159. maddesinin ilk fıkrasına dayandırmıştır. · Hak kaybı doğmuştur.',
        'Belediye arsa payını düzeltmiştir. · Bu husus kabul edilmiştir.']);
});

test('a row without a label on top of a page stays a row where other rows have none either', async () => {
    const xs = [72, 162, 522];
    const [first, second] = [new PdfPage(), new PdfPage()];
    const entry = (target, y, date, lines) => lines.reduce((own, text, k) => own.text(167, y + 14 + k * 14, text), target.text(77, y + 14, date));
    first.table(xs, [654, 690, 726, 762], []);
    entry(first, 654, '03.02.2024', ['Tanık beyanları alınmış ve dosyanın bilirkişi heyetine', 'gönderilmesine oy birliğiyle karar verilmiştir']);
    entry(first, 690, '', ['Bilirkişi raporu dosyaya ibraz edilmiş ve taraf vekillerine', 'usulüne uygun biçimde tebliğ olunmuştur']);
    entry(first, 726, '05.06.2024', ['Mahkemece ek rapor alınmasına karar verilmiş ve duruşma', 'bilirkişinin başvurusu üzerine ileri bir tarihe bırakılmış']);
    second.table(xs, [72, 108, 144], []);
    entry(second, 72, '', ['Davalı vekili rapora karşı itirazlarını sunmuş ve yeniden', 'inceleme yapılmasını talep etmiştir']);
    entry(second, 108, '09.09.2024', ['Taraflara son beyanları için iki haftalık süre verilmiş', 've dosya karar için incelemeye alınmıştır']);
    second.paragraph(220, BODY);
    const [table] = tablesOf(await convert([first, second]));
    assert.deepEqual(viewOf(table).map(row => row.split(' ').slice(0, 3).join(' ')), ['03.02.2024 · Tanık', ' · Bilirkişi', '05.06.2024 · Mahkemece', ' · Davalı', '09.09.2024 · Taraflara']);
});

test('a row the page\'s end cuts stays whole in a table with one line down and none at its sides', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    for (const y of [690, 708, 726]) first.line(72, y, 522, y);
    first.line(172, 690, 172, 772);
    write(first, [72, 172], [690, 708, 726], [['Başlık', 'Değerlendirme'], ['Fazla Çalışma', 'Aidat borcu avans almaksızın ödenmiştir.']]);
    first.text(77, 740, 'Ödeme Planı');
    ['Site sakinleri onaylı projeye aykırı bölümü görmezden', 'gelmiştir ve bunun üzerine başka bir açıklama da bugüne', 'kadar getirilmemiştir, aksine arsa payının düzeltilmesi'].forEach((text, i) => first.text(177, 740 + i * 14, text));
    for (const y of [72, 104, 122]) second.line(72, y, 522, y);
    second.line(172, 72, 172, 122);
    second.text(177, 86, 'için ayrıca dava açılmıştır.').text(77, 118, 'Devir Yasağı').text(177, 118, 'Borçlu şirket levhayı düzeltmiştir.');
    second.paragraph(200, BODY);
    const [table, ...others] = tablesOf(await convert([first, second]));
    assert.equal(others.length, 0);
    assert.deepEqual(viewOf(table).slice(2), ['Ödeme Planı · Site sakinleri onaylı projeye aykırı bölümü görmezden gelmiştir ve bunun üzerine başka bir açıklama da bugüne ' +
        'kadar getirilmemiştir, aksine arsa payının düzeltilmesi için ayrıca dava açılmıştır.', 'Devir Yasağı · Borçlu şirket levhayı düzeltmiştir.']);
});

test('a justified text stays so in a cell with more room at one side than the table\'s others', async () => {
    const xs = [72, 297, 522];
    const target = page({ after: 500 }).table(xs, [120, 138, 246, 354], [['Türkçe metin', 'Yabancı metin']]);
    const text = 'Avukat, adli yardım isteminin kabul edilmesinden sonra işe ilişkin bilgi ve belgeleri en geç on gün içinde büroya bildirir ve bunun için ayrıca ücret istemez.';
    [151, 259].forEach(y => [[77, 280], [314, 517]].forEach(([left, right]) => target.paragraph(y, text, { left, right, size: 11, leading: 14, justify: true, indent: y > 200 ? 18 : 0 })));
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(Array.from(table.rows.slice(1), row => Array.from(row.cells, cell => blocksOf(cell).map(({ alignment }) => alignment).join(' ')).join(' · ')), ['justify · justify', 'justify · justify']);
});

test('the first line of a name over the level of the row\'s other cells is no heading over them', async () => {
    const xs = [72, 137, 222, 297, 402];
    const target = across(page(), [120, 150, 168, 186], [72, 402]);
    target.text(142, 132, 'Kâzım').text(77, 145, 'Kâtip').text(142, 145, 'Erdoğmuş').text(227, 145, 'Salon').text(302, 145, 'B-8');
    write(target, xs, [150, 168, 186], [['Taraf', 'Yayıncılık', 'Talep', '196,88 TL'], ['Harç', '268,66 TL', 'Celse', '4']]);
    assert.deepEqual(viewOf(tablesOf(await convert(target))[0]), ['Kâtip · Kâzım Erdoğmuş · Salon · B-8', 'Taraf · Yayıncılık · Talep · 196,88 TL', 'Harç · 268,66 TL · Celse · 4']);
});

test('numbers of two and three digits in the middle of their column are centered though one ends where the heading does', async () => {
    const xs = [72, 172, 236.8, 372];
    const rows = [['Kalem', 'Miktar', 'Tutar'], ['Nakliye', '243', '1.507.818,63'], ['Tesisat', '47', '605,09'], ['Boya', '97', '45.250,00'], ['Çatı', '157', '1.250,00']];
    const target = set(across(page(), levels(5), [72, 372]), xs, 120, rows, ['lll', 'lcr'], 5.4);
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(alignedOf(table).slice(1), ['lcr', 'lcr', 'lcr', 'lcr']);
});

test('a text as wide as its cell and more hides the margin of none of the others', async () => {
    // The dates' right margin is gone, as where a program doesn't break them
    const xs = [72, 152, 232.5, 298.5, 402];
    const rows = [['Ad', 'Kimlik', 'Tarih', 'Not'], ...['Ayşe', 'Ali Can', 'Veli'].map((name, i) => [name, '00000000000', `0${i + 1}.01.2024`, ['Uzun bir not', 'Kısa', 'Orta boy'][i]])];
    const target = set(page().table(xs, levels(4), []), xs, 120, rows, ['cccc', 'llll'], 6);
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(alignedOf(table).slice(1), ['llll', 'llll', 'llll']);
});

test('a column whose texts begin nearer to its line than the others\' gets no negative indent', async () => {
    const target = page().table([72, 297, 522], levels(3), []);
    ['A payı yüksektir', 'B payı', 'C azdır'].forEach((text, i) => target.text(72.2, 133 + i * 18, text).text(304, 133 + i * 18, ['Bir', 'İkinci', 'Üç'][i]));
    const [table] = tablesOf(await convert(target));
    assert.ok(table.rows.every(({ cells }) => cells.every(cell => blocksOf(cell).every(block => block.alignment === 'left' && !(block.firstLineIndent < 0) && !(block.leftIndent < 0)))));
});

test('the columns of the page before go on beside a tall table, so what is cut by the end of the first is read first', async () => {
    const text = (name, count) => Array.from({ length: count }, (_, i) => `${name}${i}`).join(' ');
    const column = (own, left, top, words) => own.paragraph(top, `${words} biter.`, { left, right: left + 210, size: 11, leading: 15 });
    const draw = (own, left, top, some) => own.table([left, left + 110, left + 165, left + 210], Array.from({ length: some.length + 1 }, (_, i) => top + i * 26), some, { size: 10 });
    const first = new PdfPage();
    column(first, 72, 90, text('davacının', 170));
    column(first, 313, 90, text('davalının', 170));
    const heading = ['Sorumlu', 'Kusur', 'Pay'];
    const rows = Array.from({ length: 8 }, (_, i) => [`Kurum${i + 1}`, `%${30 + i}`, `${i + 1}/20`]);
    const second = new PdfPage();
    column(second, 72, 90, text('bilirkişinin', 20));
    // (The first column ends here, as one of a section that ends on the page does)
    draw(second, 72, 262, [heading, rows[0]]);
    draw(second, 313, 78, [heading, ...rows.slice(1)]);
    column(second, 313, 312, text('mahkemenin', 20));
    const result = await convert([first, second]);
    const told = JSON.stringify(result.blocks || result);
    const places = ['bilirkişinin19', 'Kurum1"', 'Kurum2"', 'Kurum8"', 'mahkemenin0'].map(word => told.indexOf(word));
    assert.ok(places.every((at, i) => at >= 0 && (i === 0 || at > places[i - 1])), String(places));
});

test('a bold label that fills its column stays apart from the value that touches it', async () => {
    const labels = [['Taraf', 'Akça Yapı', 'Salon', 'B-19'], ['Hâkim', 'Şule Yağcı', 'Talep', '750,00'], ['Duruşma', '28 Ocak 2017', 'Süre', '2 hafta'], ['Kâtip', 'Defne Kaya', 'Harç', '335,57']];
    const target = across(page(), levels(4), [100, 400]);
    const value = 106 + widthOf('Duruşma', 12);
    labels.forEach((row, i) => row.forEach((text, k) => target.text([106, value, 266, 326][k], 133 + i * 18, text, { font: k % 2 === 0 ? 'B' : 'T' })));
    assert.deepEqual(viewOf(tablesOf(await convert(target))[0]), labels.map(row => row.join(' · ')));
});

test('a heading that fills its cell is centered as those beside it, whatever its column is', async () => {
    const xs = [72, 172, 250, 330, 404.3];
    const rows = [['Ad', 'Tarih', 'Masraf', 'Toplam para'], ['Ayşe Kaya', '01.02.2024', '10,00', '1.000,00'], ['Ali', '02.02.2024', '110,00', '900,00'], ['Veli Can', '03.02.2024', '5,00', '50,00']];
    const target = set(page().table(xs, levels(4), []), xs, 120, rows, ['cccl', 'llll'], 5.5);
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(alignedOf(table), ['cccc', 'llll', 'llll', 'llll']);
});

test('single digits in the middle of a narrow column are centered, however wide its margins are', async () => {
    const xs = [72, 102, 342, 412];
    const rows = [['1', 'Teslim süresinde yapıldı mı', 'Evet'], ['2', 'Bedel ödendi mi', 'Hayır'], ['3', 'Ayıp bildirildi mi', 'Evet'], ['4', 'Onarım istendi mi', 'Kısmen']];
    const target = set(page().table(xs, levels(4), []), xs, 120, rows, ['clc'], 5.4);
    assert.deepEqual(alignedOf(tablesOf(await convert(target))[0]), ['clc', 'clc', 'clc', 'clc']);
});

test('a heading at the left stays there though it ends where the centered values under it do', async () => {
    const heading = 'Belge No';
    const codes = ['A-4181', '0927 C', 'B-0492', '6047 B'];
    // The codes end two thirds of a point before and after the heading's end
    const center = 172 + 5.4 + widthOf(heading, 11) - (widthOf(codes[0], 11) + widthOf(codes[1], 11)) / 4;
    const end = 172 + (center - 172) * 2;
    const target = across(page(), levels(5), [72, end + 100]);
    [['Tarih', 'Tutar'], ['14.04.2023', '207.818,47 TL'], ['19.03.2021', '2.212.494,85 TL'], ['26.08.2022', '754,81 TL'], ['14.11.2021', '973,60 TL']].forEach(([date, sum], i) => {
        target.text(77.4, 133 + i * 18, date, { size: 11 }).text(end + 5.4, 133 + i * 18, sum, { size: 11 });
        if (i === 0) target.text(177.4, 133, heading, { size: 11 });
        else target.text(center - widthOf(codes[i - 1], 11) / 2, 133 + i * 18, codes[i - 1], { size: 11 });
    });
    assert.deepEqual(alignedOf(tablesOf(await convert(target))[0]), ['lll', 'lcl', 'lcl', 'lcl', 'lcl']);
});

test('a centered text stays whole in its box though two of its lines happen to begin at the same place', async () => {
    const lines = ['Davalı idare on sekiz mayıs', 'tarihinde ortak alan giderlerini', 'resmî kanaldan sunmuştur. Kiracı', 'personel özlük dosyasını kısmen', 'de olsa kabul etmiştir. Saat 14.',
        'sıralarında vekili hasar gören', 'bölümü teslim etmiştir.'];
    // The third line is a point and a half wider than the second, so they begin closer to each other than they end
    const spacing = 1.45 / lines[2].replace(/ /g, '').length;
    const width = widthOf(lines[2], 13) + 1.45 + 14.7;
    const target = page().table([72, 72 + width], [120, 230], []);
    lines.forEach((line, i) => {
        const start = 72 + (width - widthOf(line, 13)) / 2;
        if (i === 2) target.spread(start - 0.6, 135 + i * 15, line, { size: 13, gap: 3.25, spacing, spaces: true });
        else target.text(start, 135 + i * 15, line, { size: 13 });
    });
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(Array.from(blocksOf(table.rows[0].cells[0]), block => `${block.alignment} ${textOf(block)}`), [`center ${lines.join(' ')}`]);
});

test('a heading too wide for its narrow column doesn\'t move the edge the texts of the others show', async () => {
    const [from, first, second, to] = [72, 112.5, 192.5, 272.5];
    const target = across(page(), levels(5), [from, to]);
    const middle = (y, x0, x1, text) => target.text((x0 + x1 - widthOf(text, 10)) / 2, y, text, { size: 10 });
    [['Taksit', 'Vade', 'Tutar'], ['1.', '17.01.2020', '930,16 TL'], ['2.', '15.02.2020', '3.513,51 TL'], ['3.', '13.03.2020', '842,68 TL'], ['4.', '13.04.2020', '54,90 TL']].forEach(([number, date, sum], i) => {
        if (i === 0) target.text(82.5, 133, number, { size: 10 });
        else middle(133 + i * 18, from, first, number);
        middle(133 + i * 18, first, second, date);
        middle(133 + i * 18, second, to, sum);
    });
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(alignedOf(table).slice(1), ['ccc', 'ccc', 'ccc', 'ccc']);
    const total = table.columnWidths.reduce((sum, width) => sum + width, 0);
    // (Widths are written in whole numbers)
    [40.5, 80, 80].forEach((width, i) => assert.ok(Math.abs(table.columnWidths[i] / total - width / 200.5) < 0.01, String(table.columnWidths)));
});

test('a ruled table whose heading has names over two columns each is one table, however its amounts stand', async () => {
    const target = page();
    const xs = [56, 172, 263, 356, 447, 539];
    const ys = Array.from({ length: 12 }, (_, i) => 118.5 + i * 19.2);
    ys.forEach((y, i) => xs.slice(1).forEach((x, k) => { if (i !== 1 || k > 0) target.line(xs[k], y, x, y); }));
    const right = (x, y, text) => target.text(x - 4 - widthOf(text, 9.5), y, text, { size: 9.5 });
    const center = (from, to, y, text) => target.text((from + to - widthOf(text, 9.5)) / 2, y, text, { size: 9.5, font: 'B' });
    center(172, 356, 131.5, 'Ödenen Tutarlar');
    center(356, 539, 131.5, 'Ödenmesi Gereken');
    center(56, 172, 141, 'Dönem');
    ['Asıl', 'Ek', 'Asıl', 'Ek'].forEach((text, i) => center(xs[i + 1], xs[i + 2], 151, text));
    const rows = [['14.120,30', '627,82', '5.226.161,61', '2.086.253,29'], ['94,71', '970,85', '6.305.628,98', '49,23'], ['390.151,59', '80.085,84', '3.522.622,71', '59.959,14'], ['231,92', '1.392.777,73', '550,37', '5.504.842,82'], ['7.708.906,72', '95.744,46', '2.777.790,26', '88.594,52'], ['41.653,36', '168,55', '1.076.255,31', '43.692,74'], ['194,37', '510,11', '330,69', '1.430.121,08'], ['826,14', '2.641.560,91', '5.254.477,70', '712,66'], ['3.169.632,92', '811,67', '323,23', '861,07']];
    rows.forEach((cells, i) => {
        target.text(60, 170 + i * 19.2, `Mayıs ${2010 + i}`, { size: 9.5 });
        cells.forEach((text, k) => right(xs[k + 2], 170 + i * 19.2, text));
    });
    assert.deepEqual(tablesOf(await convert(target)).map(table => table.rows.length), [11]);
});

test('in a frame with a line down it, labels in the middle of their rows keep their own values', async () => {
    const target = page();
    target.line(72, 120, 522, 120).line(72, 330, 522, 330).line(72, 120, 72, 330).line(180, 120, 180, 330).line(522, 120, 522, 330);
    const label = (y, text) => target.text(77, y, text, { font: 'B' });
    const value = (y, text) => target.text(186, y, text);
    label(138, 'Teminat'); value(138, '81.143,90 TL');
    label(164, 'Ek Koşullar');
    value(190, 'Örnek Ambalaj San. ve Tic. A.Ş.'); label(198.3, 'Taraflar'); value(206.6, 'Deneme Seramik A.Ş.');
    label(233, 'Sözleşme'); value(241.3, '06.07.2016'); label(249.6, 'Tarihi');
    value(276, 'Örnek yönetim uyarı levhasını toplantıda onarmıştır. Deneme'); value(292.6, 'günü encümen projeye aykırı bölümü tek taraflı olarak kayda'); value(309.2, 'geçirmiştir.'); label(292.6, 'Kapsam');
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table).map(row => row.replace(/\s+/g, ' ').slice(0, 45)), [
        'Teminat · 81.143,90 TL', 'Ek Koşullar · ', 'Taraflar · Örnek Ambalaj San. ve Tic. A.Ş.|Den', 'Sözleşme|Tarihi · 06.07.2016', 'Kapsam · Örnek yönetim uyarı levhasını toplan'
    ].map(row => row.slice(0, 45)));
});

test('under a colored heading without lines, each of several totals further in is a row of its own', async () => {
    const target = page();
    const xs = [72, 225, 331, 437, 552];
    const rows = [['Hizmet Kalemi', 'Miktar', 'Birim Fiyat', 'Tutar'], ['Nakliye işi', '182', '312,69 TL', '5.902,57 TL'], ['Yemek yardımı', '141', '810,40 TL', '515,70 TL'], ['', '', 'Ara Toplam', '6.418,27 TL'], ['', '', 'KDV (%20)', '1.283,65 TL'], ['', '', 'Genel Toplam', '7.701,92 TL']];
    xs.slice(1).forEach((x, i) => target.fill(xs[i], 120, x, 136, '0.85 0.89 0.95'));
    rows.forEach((cells, i) => cells.forEach((text, j) => text && target.text(xs[j] + 5, 132 + i * 16, text, { size: 10 })));
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), rows.map(cells => cells.join(' · ')));
});

test('a name in two lines is aligned as they are, and values with one middle stand in the middle', async () => {
    const target = new PdfPage();
    const [xs, size] = [[72, 170, 204, 238, 272, 306], 10];
    // The shorter line of each name begins under the longer one
    const names = xs.slice(1, -1).map(x => x + 9);
    target.table(xs, [100, 132, 150, 168], [], { size });
    target.text(77, 113, 'Örnek ölçüt', { size });
    names.forEach((x, i) => target.text(x, 113, 'Aday', { size }).text(x, 126, 'ABCD'[i], { size }));
    ['Birinci', 'İkinci'].forEach((name, r) => {
        target.text(77, 145 + r * 18, name, { size });
        xs.slice(1, -1).forEach((x, i) => target.text(x + 12, 145 + r * 18, String(45 + r * 36), { size }));
    });
    const codes = ['F-6700', 'A-8453', 'C-4790', 'WM-607', 'II-230'];
    const [left, middle, right] = [72, 360, 430];
    codes.forEach((code, i) => target.line(left, 300 + i * 13, right, 300 + i * 13).text(77, 309 + i * 13, `Örnek kayıt ${i}`, { size }).text(395 - widthOf(code, size) / 2, 309 + i * 13, code, { size }));
    target.line(left, 365, right, 365).line(left, 300, left, 365).line(right, 300, right, 365).line(middle, 300, middle, 365);
    const tables = tablesOf(await convert(target));
    assert.deepEqual(Array.from(tables[0].rows[0].cells).slice(1).map(cell => blocksOf(cell)[0].alignment), ['left', 'left', 'left', 'left']);
    assert.deepEqual(Array.from(tables[1].rows, row => blocksOf(row.cells[1])[0].alignment), codes.map(() => 'center'));
});

test('a label with an empty value is a row where every cell has a line of its own', async () => {
    const target = new PdfPage();
    const rows = [['Ek Koşullar', ''], ['Süre', '47 ay'], ['Bedel', '68.361,16 TL'], ['İrtibat Kişisi', 'Örnek Kişi'], ['Taraflar', 'Örnek Ltd. Şti.']];
    for (let i = 0; i <= rows.length; i++) target.line(72, 100 + i * 16, 216, 100 + i * 16).line(216.4, 100 + i * 16, 523, 100 + i * 16);
    rows.forEach((cells, i) => cells.forEach((text, k) => text && target.text([78, 222][k], 112 + i * 16, text, { size: 10 })));
    const tables = tablesOf(await convert(target));
    assert.equal(tables.length, 1);
    assert.equal(tables[0].rows.length, 5);
});

test('the last line of a row that a page\'s end cut belongs to it, though nothing stands beside it on the next page', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    const [left, right, size] = [72, 470, 10];
    const row = (target, y, number, lines, answer) => {
        const middle = y + 12 + (lines.length - 1) * 6.5;
        lines.forEach((text, i) => target.text(100, y + 12 + i * 13, text, { size }));
        if (number) target.text(77, middle, number, { size }).text(436, middle, answer, { size });
        target.line(left, y, right, y);
        return y + lines.length * 13 + 5;
    };
    const texts = ['Örnek heyet depodaki sayım farkını avans almaksızın gündeme almış', 've buna ilişkin yeni bir tarih de belirlenmemiştir.'];
    first.paragraph(80, `${BODY} ${BODY} ${BODY}`);
    let y = 660;
    y = row(first, y, '1', texts, 'Evet');
    y = row(first, y, '2', texts, 'Hayır');
    y = row(first, y, '3', ['Deneme firması farkın örneğini ekte sunulan yazıyla almış ve bu'], 'Evet');
    first.line(left, y, right, y);
    y = row(second, 72, '', ['belgeye göre rayiç değer esas alınmalıdır.'], '');
    y = row(second, y, '4', texts, 'Kısmen');
    y = row(second, y, '5', texts, 'Evet');
    second.line(left, y, right, y).paragraph(y + 40, BODY);
    const [table, ...others] = tablesOf(await convert([first, second]));
    assert.equal(others.length, 0);
    assert.ok(viewOf(table).some(text => /yazıyla almış ve bu belgeye göre rayiç/.test(text)), viewOf(table).join(' / '));
});

test('a note and a list between a ruled table and the names over the next one belong to neither', async () => {
    const page = new PdfPage();
    const [left, right, size] = [72, 520, 9.5];
    const rows = [['Tarih', 'Açıklama', 'Belge No', 'Tutar'], ['05.01.2022', 'Baskı ve cilt', 'C-4719', '48.882,02'], ['22.01.2025', 'Yazılım bakımı', 'A-2169', '38.677,77'], ['TOPLAM', '', '', '1.712.482,69']];
    let y = page.paragraph(80, BODY) + 20;
    const place = (cells, starts, at, options) => cells.forEach((text, i) => text && page.text(starts[i], at, text, options));
    page.line(left, y, right, y);
    for (const cells of rows) {
        place(cells, [77, 200, 360, 450], y + 12, { size });
        y += 17;
        page.line(left, y, right, y);
    }
    page.text(77, y + 12, '* Tutarlara örnek vergi dâhil değildir.', { size: 8 });
    ['a. Örnek kişiler ölçüm sonuçlarını kurala aykırı olarak sunmuştur.', 'b. Deneme kişisi adına sözleşme düzenlenmiştir ve sunulmuştur.', 'c. Kuruluş fatura asıllarını gerekçe göstermeksizin geri almıştır.']
        .forEach((text, i) => page.text(77, y + 38 + i * 13, text, { size }));
    y += 90;
    place(['No', 'Vade Tarihi', 'Ödenecek Tutar', 'Bakiye'], [110, 230, 350, 470], y, { size: 8, font: 'B' });
    page.line(left, y + 4, right, y + 4);
    for (let i = 0; i < 6; i++) place([`${i + 1}`, `0${i + 1}.02.2021`, `${i + 2}13,78`, `${i + 4}31,98`], [112, 230, 350, 470], y + 15 + i * 12, { size: 8 });
    const tables = tablesOf(await convert([page]));
    assert.ok(!tables.flatMap(viewOf).some(text => /Örnek kişiler|Tutarlara|Kuruluş/.test(text)), tables.flatMap(viewOf).join(' / '));
});

test('answers in the middle of a column whose sides aren\'t drawn are centered, the first row\'s as well', async () => {
    const page = new PdfPage();
    const size = 11;
    page.paragraph(80, BODY);
    ['Hayır', 'Evet', ''].forEach((answer, i) => {
        const y = 200 + i * 50;
        page.fill(57, y, 95, y + 50, '0.85 0.9 0.95').text(73.5, y + 15, String(i + 1), { size });
        ['Örnek heyet depodaki sayım farkını ortak bir kararla gündeme almış', 've buna ilişkin yeni bir tarih de belirlenmemiştir.']
            .forEach((text, k) => page.text(101, y + 15 + k * 14, text, { size }));
        if (answer) page.text(500 - widthOf(answer, size) / 2, y + 15, answer, { size });
    });
    page.line(57, 350, 95, 350).line(95, 350, 462, 350).line(462, 350, 539, 350);
    const [table] = tablesOf(await convert([page]));
    assert.deepEqual(Array.from(table.rows, ({ cells }) => cells.at(-1).paragraphs[0].alignment).slice(0, 2), ['center', 'center']);
});

test('a table\'s last row alone on the next page, between two lines as wide, is its own', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    const [left, right, size] = [72, 505, 10];
    const starts = [77, 230, 285, 340, 430];
    const row = (target, y, cells) => {
        cells.forEach((text, i) => target.text(starts[i], y + 12, text, { size }));
        target.line(left, y + 17, right, y + 17);
        return y + 17;
    };
    let y = first.paragraph(80, Array(18).fill(BODY).join(' ')) + 10;
    assert.ok(y > 500 && y < 660, String(y));
    first.line(left, y, right, y);
    y = row(first, y, ['Hizmet Kalemi', 'Birim', 'Miktar', 'Fiyat', 'Tutar']);
    for (let i = 0; y < 740; i++) y = row(first, y, ['Örnek hizmet', 'saat', `${i + 11}`, `${i + 3}21,24`, `${i + 1}95,71`]);
    second.line(left, 72, right, 72);
    row(second, 72, ['Cam değişimi', 'ay', '47', '931,54', '455,47']);
    second.paragraph(130, BODY);
    const parsed = await convert([first, second]);
    const tables = tablesOf(parsed);
    assert.equal(tables.length, 1);
    assert.deepEqual(viewOf(tables[0]).at(-1), 'Cam değişimi · ay · 47 · 931,54 · 455,47');
});

test('what follows a last row without a line under it isn\'t in the table, though another line as wide comes further down', async () => {
    const page = new PdfPage();
    const [left, right, size] = [72, 520, 12];
    page.line(left, 100, right, 100);
    const rows = ['Haziran 2015', 'Kasım 2016', 'Haziran 2017', 'Kasım 2018', 'Temmuz 2019'];
    rows.forEach((month, i) => {
        const y = 115 + i * 21;
        page.text(77, y, month, { size });
        [270, 390, 512].forEach((x, k) => page.right(x, y, `${i + 1}${k + 2}3.44${k},${i + 10}`, { size }));
        if (i < rows.length - 1) page.line(left, y + 6, right, y + 6);
    });
    page.text(108, 228, 'Örnek kanun gereğince davanın reddi gerekir.', { size }).text(72, 270, '2- Örnek Yasağı', { size: 14, font: 'B' });
    page.line(left, 290, right, 290);
    page.paragraph(330, BODY);
    const parsed = await convert([page]);
    const [table] = tablesOf(parsed);
    assert.equal(viewOf(table).at(-1), 'Temmuz 2019 · 523.440,14 · 533.441,14 · 543.442,14');
    assert.ok(!viewOf(table).some(text => /Örnek/.test(text)), viewOf(table).join(' / '));
});

test('the line over a table\'s further rows on the next page is not written as a blank', async () => {
    const [first, second] = [new PdfPage(), new PdfPage()];
    const [left, right, size] = [72, 540, 10];
    const starts = [77, 120, 440];
    const heading = (target, y) => {
        ['No', 'İş Tanımı', 'Bitiş'].forEach((text, i) => target.text(starts[i], y + 12, text, { size, font: 'B' }));
        target.line(left, y, right, y);
    };
    let y = first.paragraph(80, Array(22).fill(BODY).join(' ')) + 10;
    assert.ok(y > 560 && y < 700, String(y));
    heading(first, y);
    for (let i = 1; i < 4; i++) {
        y += 17;
        first.line(left, y, right, y);
        [String(i), 'Örnek belge ve ekleri', `0${i}.05.2021`].forEach((text, k) => first.text(starts[k], y + 12, text, { size }));
    }
    first.line(left, y + 17, right, y + 17);
    heading(second, 72);
    // (A name over all columns and a row of two lines stand between them)
    second.text(77, 118, 'B. Örnek Kapsamı ve Garanti Belgeleri', { size, font: 'B' });
    [[4, 101], [5, 135], [6, 164]].forEach(([i, at]) => [String(i), 'Deneme sözleşmesi ve ekleri', `0${i}.06.2021`].forEach((text, n) => second.text(starts[n], at, text, { size })));
    second.text(120, 147, 've buna ilişkin belgeler', { size });
    second.line(left, 170, right, 170);
    second.paragraph(210, BODY);
    const parsed = await convert([first, second]);
    const lines = Array.from(parsed.elements).filter(({ type }) => type === 'paragraph').map(({ runs }) => runs.map(({ text }) => text || '').join(''));
    assert.ok(!/^_{10}/.test(lines.find(text => /_{10}|Deneme/.test(text)) || ''), lines.join(' / '));
});

test('a header under a line, a heading and a title over a table as wide are no row of it', async () => {
    const page = new PdfPage();
    const [left, right, size] = [50, 458, 9];
    const middle = (y, text, options) => page.text((left + right - widthOf(text, options.size)) / 2, y, text, options);
    page.line(left, 38, right, 38);
    middle(47, 'Örnek Mahallesi, Deneme Sokak No:34/27', { size });
    middle(59, 'EK-1 LİSTE VE ÇİZELGELER', { size: 9.5, font: 'B' });
    page.text(left, 104, 'Kusur Oranları', { size: 9.5, font: 'B' });
    const rows = [['Ödeme Şekli', 'Örnek belgeye göre belirlenir'], ['Demirbaşlar', 'Kombi'], ['Kefil', 'Örnek Kişi'], ['Kullanım Şekli', 'Konut olarak'], ['Adres', 'Deneme Sokak No:20']];
    let y = 113;
    page.line(left, y, right, y);
    for (const [label, value] of rows) {
        page.text(55, y + 15, label, { size, font: 'B' }).text(178, y + 15, value, { size });
        if (label === 'Ödeme Şekli') page.text(178, y + 27, 've ayrıca bildirilir', { size });
        y += label === 'Ödeme Şekli' ? 40 : 34;
        page.line(left, y, right, y);
    }
    page.paragraph(y + 40, BODY);
    const [table] = tablesOf(await convert([page]));
    assert.equal(viewOf(table).length, rows.length, viewOf(table).join(' / '));
    assert.ok(!viewOf(table).some(text => /Mahallesi|EK-1|Kusur/.test(text)), viewOf(table).join(' / '));
});

test('two tables of dots with an edge at one place are no table together, whatever stands between them', async () => {
    const page = new PdfPage();
    const dots = (x0, y0, x1, y1) => {
        const isAcross = y0 === y1;
        for (let at = isAcross ? x0 : y0; at < (isAcross ? x1 : y1) + 0.01; at += 1.5) page.fill(isAcross ? at : x0, isAcross ? y0 : at, (isAcross ? at : x0) + 0.75, (isAcross ? y0 : at) + 0.75, '0.25 0.25 0.25');
    };
    const table = (xs, ys, rows) => {
        // (The lines down end a hair under the last one across)
        for (const y of ys) dots(xs[0], y, xs[xs.length - 1], y);
        for (const x of xs) dots(x, ys[0] + 0.02, x, ys[ys.length - 1] + 0.02);
        rows.forEach((row, i) => row.forEach((text, k) => page.text(xs[k] + 5, ys[i] + 14, text, { size: 10 })));
    };
    table([72, 165, 478.5], [100, 119.5, 139], [['Aylık Kira', '476,15 TL'], ['Süre', '12 ay']]);
    const text = 'Arsa sahipleri 19/11/2022 tarihinde fatura asıllarını eksiksiz biçimde talep etmiştir.';
    for (let i = 0; i < 6; i++) page.text(72, 170 + i * 18, text);
    const ys = Array.from({ length: 10 }, (_, i) => 300 + i * 16.5);
    table([72, 123, 243, 370.5, 478.5], ys, ys.slice(1).map((_, i) => [`${i + 1}`, `0${i + 1}.01.2021`, `${400 + i},50 TL`, `${300 + i},25 TL`]));
    const { parsed } = await convertPdf(buildPdf([page]));
    assert.deepEqual(tablesOf(parsed).map(({ rows }) => rows.length), [2, 9]);
    assert.ok(outline(parsed).some(own => !own.startsWith('<') && own.includes(text)));
});

test('names in the middle over rows at the left are those of one table, in stretched text as well', async () => {
    const page = new PdfPage();
    const xs = [72, 190, 308, 426, 544];
    const size = 10;
    for (let i = 0; i < 13; i++) page.line(72, 90 + i * 16, 544, 90 + i * 16, 0.75);
    page.text(260, 101, 'Kira Bedeli (TL)', { font: 'B', size });
    ['Ay', 'Ödenen', 'Ödenecek', 'Fark'].forEach((text, k) => page.text((xs[k] + xs[k + 1] - widthOf(text, size)) / 2 + 14, 117, text, { font: 'B', size }));
    [['Mayıs', '85,99', '55,51', '4,12'], ['Ocak', '41,23', '34,03', '68,82'], ['Nisan 2017', '567,75', '788,21', '1.366.562,58'], ['Ekim 2018', '2.413.749,90', '2.055,58', '1.021.112,77'],
        ['Temmuz 2019', '47.000,57', '465.126,51', '32.050,67'], ['Ekim 2020', '94,11', '709,97', '690.668,15'], ['Ocak 2021', '9.221,27', '31.423,43', '1.494.360,86'],
        ['Kasım 2022', '5.618,22', '1.826.849,31', '230,06'], ['Mayıs 2023', '16.347,05', '42.548,62', '13.165,43'], ['Ağustos 2024', '702,45', '853,85', '852.318,41']]
        .forEach((row, i) => row.forEach((text, k) => page.text(xs[k] + 5, 133 + i * 16, text, { size })));
    const tables = tablesOf((await convertPdf(buildPdf([page]))).parsed);
    assert.equal(tables.length, 1);
    assert.ok(tables[0].rows.length > 10, viewOf(tables[0]).join('\n'));
});

test('the text of an item over a line that begins a table stays a paragraph', async () => {
    const target = new PdfPage();
    ['Teslim tutanağı tarafların huzurunda düzenlenmiş ve imza altına alınmıştır,', 'tutanağın bir örneği dosyaya sunulmuş olup içeriği taraflarca kabul edildi,', 'ayrıca 45.039,14 TL tutarındaki bedel ihtirazi kayıtla ödendiği için dosya', 'incelenmiş ve eksik belgeler tamamlanmıştır.']
        .forEach((text, i) => target.text(108, 90 + i * 14, text, { size: 11 }));
    target.text(72, 90, '09-', { size: 11 });
    [72, 145, 325, 425].forEach((x, i, all) => target.line(x, 142, all[i + 1] || 522, 142));
    const rows = [NAMES, ...DUES, ['5', 'Ulaşım gideri', '11.07.2022', '60,00']];
    writeCells(target, PLACES, rows, 155);
    const [table] = tablesOf(await convert(target));
    assert.ok(!table || !flat(table).join().includes('Teslim'), String(table && flat(table)));
});

test('a title right over the edge between its two names leaves no empty column', async () => {
    const target = page({ after: 320 });
    const sides = [72, 132, 292, 452, 522];
    for (const y of [106, 150, 171, 192, 213, 234]) sides.slice(1).forEach((x, i) => target.line(sides[i], y, x, y));
    for (const [from, to, text] of [[72, 132, 'Ay'], [132, 452, 'Kira Bedeli (TL)'], [452, 522, 'Fark']]) target.text((from + to - widthOf(text, 10)) / 2 + 0.1, 121, text, { size: 10 });
    target.line(132, 128, 292, 128).line(292, 128, 452, 128);
    target.text((132 + 292 - widthOf('Ödenen', 10)) / 2, 143, 'Ödenen', { size: 10 }).text((292 + 452 - widthOf('Ödenecek', 10)) / 2, 143, 'Ödenecek', { size: 10 });
    [['Mayıs 2015', '608.242,10', '870.012,42', '8.483,16'], ['Mart 2016', '723,34', '633,23', '171,91'], ['Kasım 2017', '39.577,29', '908.014,98', '12.127,75'], ['Eylül 2018', '40.567,08', '147.083,21', '438,21']].forEach((row, i) => {
        target.text(77, 166 + i * 21, row[0], { size: 10 });
        row.slice(1).forEach((text, k) => target.right([287, 447, 517][k], 166 + i * 21, text, { size: 10 }));
    });
    assert.equal(tablesOf(await convert(target))[0].columnWidths.length, 4);
});

test('names of two lines in the middle of their columns are one heading row of a table without lines', async () => {
    const target = new PdfPage();
    target.paragraph(200, BODY.repeat(3), { size: 12 });
    const middles = [189, 227, 265, 303, 341];
    const center = (x, y, text, font) => target.text(x - widthOf(text, 10) / 2, y, text, { size: 10, font });
    middles.forEach((x, i) => center(x, 96, 'Aday', 'B') && center(x, 109, 'ABCDE'[i], 'B'));
    target.text(75, 102.5, 'Ölçüt', { size: 10, font: 'B' });
    [['Mücbir Sebepler', 76, 95, 28, 34, 89], ['Devir Yasağı', 91, 56, 75, 60, 85], ['Ödeme Planı', 5, 69, 97, 72, 72]].forEach(([name, ...values], i) => {
        target.text(75, 130 + i * 20, name, { size: 10 });
        values.forEach((value, k) => center(middles[k], 130 + i * 20, String(value)));
    });
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(flat(table)[0], 'Ölçüt · Aday A · Aday B · Aday C · Aday D · Aday E');
    assert.ok(table.rows.slice(1).every(row => row.cells.slice(1).every(cell => blocksOf(cell)[0].alignment === 'center')));
    const widths = table.columnWidths.slice(1);
    assert.ok(Math.max(...widths) < Math.min(...widths) * 1.2, String(table.columnWidths));
});

test('rows far apart under the last line all across stay in the table', async () => {
    const target = across(page({ after: 420 }), [106, 187, 268]);
    const rows = [['Davacı', 'Keşif tutanağı', 'Celp edilecek'], ['', 'Banka dekontu', 'Sunuldu'], ['', 'Tanık listesi', 'Bekleniyor'], ['Davalı', 'Nüfus kaydı', 'Bekleniyor'], ['', 'Sicil gazetesi', 'Sunuldu'], ['', 'Epikriz raporu', 'Bekleniyor'], ['Feri Müdahil', 'Tapu kaydı', 'Bekleniyor'], ['', 'Ticaret sicili', 'Sunuldu'], ['', 'Aile kaydı', 'Celp edilecek']];
    rows.forEach((row, i) => row.forEach((text, k) => text && target.text([77, 190, 415][k], 124 + i * 27, text, { size: 11 })));
    for (const y of [133, 160, 214, 241, 295, 322]) target.line(185, y, 522, y);
    const [table, ...others] = tablesOf(await convert(target));
    assert.equal(others.length, 0);
    assert.equal(table.rows.length, 9);
});

test('a row of prose whose lines stand a little unevenly stays one row', async () => {
    const target = across(page({ after: 330 }), [72, 91, 205]);
    target.text(80, 85, 'Madde', { size: 10, font: 'B' }).text(134, 85, 'Mevcut Metin', { size: 10, font: 'B' }).text(333, 85, 'Önerilen Metin', { size: 10, font: 'B' });
    const ys = [103.4, 115.4, 127.4, 142.4, 151.4, 163.4, 178.4, 190.4, 199.4];
    const left = ['Taşkın alan için ödenecek bedel her yıl', 'yeniden belirlenir ve taraflara yazılı', 'olarak bildirilir.', 'Kiracı imzalı sözleşme nüshasını iki', 'hafta önceden haber vererek tutanağa', 'bağlar. Taraflar bunun dışında kalan', 'konularda ayrıca görüşür ve anlaşmayı', 'aynı biçimde yazıya döker ve saklar.'];
    const right = ['Yüklenici tarafından ödenen tutarın iki', 'katı kadar bedel alınır ve bu bedel her', 'yıl artar; artış yönünden sözleşmenin', 'hükümleri korunur. Müvekkil şirket bu', 'teminat bedelini yazılı onay ile hemen', 'kabul eder; sigorta kuruluşu ise buna', 'göre teslim tutanağını geri alır. Bina', 'memuru hasar gören bölümü yazılı bir', 'onay alınmadan geri almaz.'];
    target.text(93, ys[0], '36', { size: 10 });
    left.forEach((text, i) => target.text(134, ys[i], text, { size: 10 }));
    right.forEach((text, i) => target.text(333, ys[i], text, { size: 10 }));
    assert.equal(tablesOf(await convert(target))[0].rows.length, 2);
});

test('two long rows with their numbers in the middle stay apart between lines drawn only down', async () => {
    const target = down(page({ after: 220 }), [61, 99, 461, 522], [106, 160]);
    [['1', ['Ne var ki, 02.01.2013 günü tanık listesini usulüne uygun biçimde', 'avans almaksızın ertelemiştir.']], ['2', ['Belediye encümeni aidat borcunun dökümünü tek taraflı olarak', 'gündeme getirmiştir.']]].forEach(([number, lines], i) => {
        lines.forEach((text, k) => target.text(107, 116 + i * 26 + k * 13, text, { size: 10.5 }));
        target.text(77, 122.5 + i * 26, number, { size: 10.5 }).text(470, 122.5 + i * 26, 'Kısmen', { size: 10.5 });
    });
    assert.equal(tablesOf(await convert(target))[0].rows.length, 2);
});

test('a numbered caption as large as the heading under it is no part of it, and a title between two names goes for both', async () => {
    const target = new PdfPage();
    target.text(72, 108, 'Tablo 7. Tanık Anlatımları', { size: 12 }).line(72, 134, 522, 134);
    writeCells(target, PLACES, [NAMES], 128, { size: 12 });
    writeCells(target, PLACES, DUES, 150, { size: 12 });
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(flat(table), rowsOf([NAMES, ...DUES]));

    const months = across(new PdfPage(), [104, 134, 197]);
    months.text(268, 115, 'Kira Bedeli (TL)', { size: 8 });
    for (const [x, text] of [[123, 'Ay'], [227, 'Ödenen'], [337, 'Ödenecek'], [460, 'Fark']]) months.text(x, 130, text, { size: 8 });
    [['Nisan 2015', '6.011,58', '310,78', '1.769,76'], ['Kasım 2016', '1.197.580,18', '195,64', '413,67'], ['Aralık 2017', '158,77', '304,50', '814,69'], ['Haziran 2018', '421,93', '15.822,85', '16.450,35']].forEach((row, i) => {
        months.text(76, 146 + i * 15, row[0], { size: 8 });
        row.slice(1).forEach((text, k) => months.right([292, 406, 519][k], 146 + i * 15, text, { size: 8 }));
    });
    const [grouped] = tablesOf(await convert(months));
    const [first] = grouped.rows;
    assert.deepEqual(Array.from(first.cells, cell => cell.colspan || 1), [1, 2, 1]);
});

test('colors that meet side by side tell the columns between a table\'s two lines', async () => {
    const xs = [72, 118, 225, 341, 456];
    const target = new PdfPage();
    const rows = Array.from({ length: 10 }, (_, i) => [String(12 + i), `${10 + i}.12.2021`, ['166,69', '2.339,72', '81,13'][i % 3], ['724,17', '28.036,92'][i % 2]]);
    rows.forEach((row, i) => xs.slice(1).forEach((x, k) => i % 2 === 0 && target.fill(xs[k], 72 + i * 16.4, x, 72 + (i + 1) * 16.4, '0.9 0.9 0.9')));
    for (const y of [72, 236]) target.line(72, y, 456, y);
    rows.forEach((row, i) => row.forEach((text, k) => {
        const y = 83.5 + i * 16.4;
        if (k < 2) target.text((xs[k] + xs[k + 1] - widthOf(text, 9)) / 2, y, text, { size: 9 });
        else target.right(xs[k + 1] - 3, y, text, { size: 9 });
    }));
    target.text(72, 300, BODY);
    const [table] = tablesOf(await convert(target));
    assert.equal(table.rows.length, 10);
    const total = table.columnWidths.reduce((sum, width) => sum + width, 0);
    xs.slice(1).forEach((x, k) => assert.ok(Math.abs(table.columnWidths[k] / total - (x - xs[k]) / 384) < 0.01, String(table.columnWidths)));
});

test('the first line of stretched text under a line is no row of a table', async () => {
    const target = new PdfPage().line(50, 124, 556, 124);
    target.text(53, 118, 'Madde', { size: 9, font: 'B' }).text(113, 118, 'Mevcut Metin', { size: 9, font: 'B' }).text(336, 118, 'Önerilen Metin', { size: 9, font: 'B' });
    [[113, 'Müvekkil'], [160, 'şirket'], [191, 'personel'], [234, 'özlük'], [265, 'dosyasını'], [311, 'elden']].forEach(([x, word]) => target.text(x, 135.4, word, { size: 9 }));
    [[145.7, 'incelemiştir; müvekkil şirket bu dosyayı hemen', ''], [156.1, 'almıştır. Yeşilova 18. Tüketici Mahkemesinin', 'Hesap bilirkişisi yazışma kayıtlarını hemen'], [166.4, 'sayılı dosyasında temerrüt oluştu.', 'reddetmiştir.'],
        [179.8, 'Tedarikçi tarafından ödenen tutarın tamamı', ''], [190.1, 'yönünden süre henüz dolmamıştır.', '']].forEach(([y, left, right]) => {
        target.text(113, y, left, { size: 9 });
        if (right) target.text(336, y, right, { size: 9 });
    });
    target.text(76, 166.4, '39', { size: 9 });
    const tables = tablesOf(await convert(target));
    assert.ok(!tables.some(table => flat(table).some(row => /personel/.test(row) && !/incelemiştir/.test(row))), String(tables.map(flat)));
});

test('labels in the middle of their rows have a column of their own under the names', async () => {
    const target = new PdfPage();
    for (const y of [72, 95, 140, 188]) target.line(71, y, 525, y);
    for (const y of [118, 163]) target.line(171, y, 525, y);
    [[110, 'Taraf'], [275, 'Delil'], [444, 'Durumu']].forEach(([x, name]) => target.text(x, 84, name, { size: 10, font: 'B' }));
    [[106.5, 'Banka dekontu', 'Bekleniyor'], [129, 'Mesaj dökümü', 'Celp edilecek'], [151.6, 'Tarihli bilirkişi raporu', 'Celp edilecek'], [175.6, 'Keşif tutanağı', 'Bekleniyor']]
        .forEach(([y, proof, state]) => target.text(173, y, proof, { size: 10 }).text(400, y, state, { size: 10 }));
    target.text(73, 163.6, 'Feri Müdahil', { size: 10 }).text(72, 300, BODY);
    const [table] = tablesOf(await convert(target));
    assert.equal(table.columnWidths.length, 3);
    assert.equal(table.rows.length, 5);
});

test('the title of a part that ends right before the next column\'s texts leaves the columns apart', async () => {
    const ys = [100, 115, 130, 145, 160, 175, 190, 205, 220];
    const target = across(page(), ys);
    const rows = [['No', 'Tanım', 'Bitiş'], ['A. Yıllık İzin'], ['1', 'Muayene kaydı', '06.09.2009'], ['2', 'Hizmet dökümü', '14.12.2021'], ['3', 'Kira formu', '14.04.2011'], ['B. Tebligat Adresleri'], ['4', 'Yangın raporu', '26.12.2012'], ['5', 'İrsaliye', '13.06.2022']];
    // The first title ends 0.1 pt before where the second column's texts begin
    const second = 79 + widthOf('A. Yıllık İzin', 9) + 0.1;
    rows.forEach((row, i) => row.forEach((text, k) => target.text([i > 0 && row.length > 1 ? 95 : 79, second, 438][k], ys[i] + 10.5, text, { size: 9 })));
    const [table] = tablesOf(await convert(target));
    assert.equal(table.columnWidths.length, 3);
    assert.deepEqual(viewOf(table).filter(row => /^\d/.test(row)), rows.filter(([first]) => /^\d/.test(first)).map(row => row.join(' · ')));
});

test('no row of a table with rows shaded in turn goes over the edge of a color, however far apart its lines are', async () => {
    const target = new PdfPage().line(72, 100, 446, 100).line(72, 325, 446, 325);
    const rows = [[['Demirbaşlar'], ['Kombi', 'Ankastre fırın', '2 adet klima']], [['Kiralananın', 'Cinsi'], ['Mesken']], [['Depozito'], ['699.468,65 TL']], [['Kira', 'Başlangıcı'], ['07.03.2014']], [['Aylık Kira'], ['6.255,21 TL']], [['Ödeme'], ['Banka havalesi']]];
    let y = 100;
    rows.forEach(([label, value], i) => {
        const height = Math.max(label.length, value.length) * 20.4;
        if (i % 2 === 1) target.fill(72, y, 446, y + height, '0.87 0.92 0.97');
        // (The label stands level with the last line of its value, and the lines of a list have space between them)
        [[label, 75, 'B'], [value, 160, 'T']].forEach(([lines, x, font]) => lines.forEach((text, k) =>
            target.text(x, y + height - 5 - (lines.length - 1 - k) * (lines.length > 2 ? 23 : 20.4), text, { size: 11, font })));
        y += height;
    });
    const [table] = tablesOf(await convert(target));
    assert.deepEqual(viewOf(table), rows.map(row => row.map(lines => lines.join(lines.length > 2 ? '|' : ' ')).join(' · ')));
});

test('a table that a title stands in the middle over shows where uneven lines of text end', async () => {
    const target = new PdfPage();
    // (Their next words had no room before 535, where the text would end with margins alike)
    ['Davaya ilişkin belgeler ekte sunulmuş olup bunların tamamının burada tek tek', 'değerlendirilmesi talep olunur.', 'Müvekkil şirketin kayıtları bilirkişi tarafından yerinde incelenmiştir ve ek', 'raporlandırılmıştır.'].forEach((text, i) => target.text(60, 90 + i * 18, text));
    const title = 'Çizelge 4: Alacaklar';
    target.text((60 + 510 - widthOf(title, 12)) / 2, 196, title);
    across(target, [204, 224, 304], [60, 510]);
    [['No', 'Açıklama', 'Tutar'], ['1', 'Kira alacağı', '12.500,00'], ['2', 'Aidat borcu', '1.250,00'], ['3', 'Yakıt gideri', '750,00'], ['4', 'Onarım', '3.400,00']]
        .forEach((row, i) => row.forEach((text, k) => target.text([64, 120, 420][k], 218 + i * 20, text, { size: 11, font: i === 0 ? 'B' : 'T' })));
    const parsed = await convert(target);
    assert.equal(tablesOf(parsed).length, 1);
    const caption = Array.from(parsed.elements).find(element => element.runs && textOf(element) === title);
    assert.equal(caption.alignment, 'center');
});

test('a long stretched paragraph between lines drawn cell by cell is a row of the table over it', async () => {
    const page = new PdfPage();
    const ys = [100, 118, 136, 154, 172, 270];
    for (const y of ys) page.line(72, y, 187, y).line(187, y, 523, y);
    [['Yetki', 'Ankara'], ['Süre', 'Bir yıl'], ['Bedel', '12.500,00 TL'], ['Teslim', 'Elden']].forEach(([label, value], i) => page.text(77, ys[i] + 13, label, { size: 10, font: 'B' }).text(192, ys[i] + 13, value, { size: 10 }));
    page.text(77, 186, 'Uyuşmazlık', { size: 10, font: 'B' });
    ['Oysa muhasebe yetkilisi teklif mektubunu iş saatleri içinde', 'yenilemiştir ve kefil örneklerini sözleşmelerindeki', 'askıya almış olup bu nedenle ilgili birimin bilgisi dışında'].forEach((text, i) => {
        page.text(192, 186 + i * 13, text, { size: 10, wordSpacing: (321 - widthOf(text, 10)) / (text.split(' ').length - 1) });
    });
    page.text(192, 225, 'teslim almıştır.', { size: 10 }).text(192, 248, 'Ayrıca teslim edilmiştir.', { size: 10 }).paragraph(300, BODY);
    const [table] = tablesOf(await convert(page));
    assert.equal(table.rows.length, 5);
    assert.match(viewOf(table)[4], /^Uyuşmazlık · Oysa .* almıştır\.\|Ayrıca teslim edilmiştir\.$/);
});
