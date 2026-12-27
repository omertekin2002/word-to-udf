const { test } = require('node:test');
const assert = require('node:assert/strict');
const { loadConverter } = require('./helpers');
const { PdfPage, buildPdf, convertPdf } = require('./helpers/pdf');

// PDFs that are damaged, locked in unusual ways or very large: what can be read is written, the rest
// is reported, and one page never takes the others with it

const plain = value => JSON.parse(JSON.stringify(value));
const page = text => new PdfPage().text(72, 80, text);

test('a drawing of very many points doesn\'t lose its page', async () => {
    const points = Array.from({ length: 130000 }, (_, i) => `${100 + i % 397} ${200 + i * 7 % 401} l`);
    const { content, codes } = await convertPdf(buildPdf([page('Planın başlığı').raw(`100 200 m ${points.join('\n')} S`)]));
    assert.ok(content.includes('Planın başlığı'));
    assert.ok(!codes.includes('pdfLostPages'));
});

test('a document of very many lines is measured, and the pitch of a size is worked out once', () => {
    const { PdfParser } = loadConverter();
    const line = i => ({ x0: 72, x1: 500 + i % 3, y: 60 + (i % 50) * 18, size: 12, words: [] });
    const pages = [{ width: 595, height: 842, tables: [], pictures: [], lines: Array.from({ length: 150000 }, (_, i) => line(i)) }];
    new PdfParser().measureText(pages);
    const { area } = pages[0];
    assert.deepEqual([area.left, area.top, area.pitchOf(12)], [72, 48, 18]);
    const start = process.cpuUsage();
    for (let i = 0; i < 20000; i++) area.pitchOf(12);
    assert.ok(process.cpuUsage(start).user < 1e6, 'asked for every line of a document');
});

test('of tens of thousands of lines on a page, each is compared only with those near it, and a table stays one', () => {
    const { PdfParser } = loadConverter();
    const rules = [];
    let read = 0;
    const add = (horizontal, at, from, to) => rules.push({
        horizontal, get at() { read++; return at; }, from, to, thickness: 0.5, order: rules.length, path: String(rules.length), color: '#000000'
    });
    for (const y of [100, 130, 160]) add(true, y, 72, 372);
    for (const x of [72, 222, 372]) add(false, x, 100, 160);
    // Short strokes apart from each other, as in a plan
    for (let i = 0; i < 5000; i++) {
        const [x, y] = [i % 100 * 20, 200 + Math.floor(i / 100) * 20];
        add(true, y, x, x + 5);
        add(false, x + 12, y + 8, y + 13);
    }
    const tables = new PdfParser().findTables({ number: 1, width: 595, height: 842, rules, fills: [], chars: [], lines: [], drawings: [], images: [], pictures: [], backdrops: [] });
    assert.ok(read < rules.length * 500, `${read} places read for ${rules.length} lines`);
    assert.equal(tables.length, 1);
    assert.deepEqual(plain(tables[0].xs).map(Math.round), [72, 222, 372]);
});
