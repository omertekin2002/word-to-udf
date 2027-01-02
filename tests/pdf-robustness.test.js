const { test } = require('node:test');
const assert = require('node:assert/strict');
const zlib = require('node:zlib');
const { loadConverter } = require('./helpers');
const { PdfPage, buildPdf, convertPdf, loadLibrary } = require('./helpers/pdf');

// PDFs that are damaged, locked in unusual ways or very large: what can be read is written, the rest
// is reported, and one page never takes the others with it

const plain = value => JSON.parse(JSON.stringify(value));
const textOf = paragraph => paragraph.runs.map(run => run.text || '').join('');
/** The document's paragraphs, empty ones as '', and page breaks as '|' */
const outline = parsed => Array.from(parsed.elements, element => (element.type === 'pageBreak' ? '|' : element.type === 'paragraph' ? textOf(element) : `<${element.type}>`));
/** The pages a note names */
const pagesOf = (parsed, code) => plain((parsed.findings.find(finding => finding.code === code) || { occurrences: [] }).occurrences).map(({ location }) => location.page);
const page = text => new PdfPage().text(72, 80, text);
const pagesNamed = count => Array.from({ length: count }, (_, i) => page(`Sayfa metni ${'abcdefgh'[i]}`));

/** Change a PDF's text without moving anything in it */
function patch(pdf, from, to) {
    const text = pdf.toString('latin1');
    assert.equal(text.split(from).length, 2, `${from} is there once`);
    assert.equal(from.length, to.length);
    return Buffer.from(text.replace(from, to), 'latin1');
}

/** The object numbers of a PDF's pages */
const kidsOf = pdf => /\/Kids \[([^\]]*)\]/.exec(pdf.toString('latin1'))[1].match(/\d+(?= 0 R)/g).map(Number);
/** The object number of the content of a page, from 0 */
const contentOf = (pdf, index) => Number([...pdf.toString('latin1').matchAll(/\/Contents (\d+) 0 R/g)][index][1]);

/** Append objects to a PDF, taking the place of those with the same numbers, as programs save changes */
function revise(pdf, objects) {
    const previous = /startxref\n(\d+)/.exec(pdf.toString('latin1'))[1];
    let end = pdf.length;
    const rows = [];
    const parts = Object.entries(objects).map(([number, body]) => {
        const part = Buffer.concat([Buffer.from(`${number} 0 obj\n`), Buffer.from(body), Buffer.from('\nendobj\n')]);
        rows.push(`${number} 1\n${String(end).padStart(10, '0')} 00000 n \n`);
        end += part.length;
        return part;
    });
    const size = Math.max(...Object.keys(objects).map(Number), 200) + 1;
    return Buffer.concat([pdf, ...parts, Buffer.from(`xref\n${rows.join('')}trailer\n<< /Size ${size} /Root 1 0 R /Prev ${previous} >>\nstartxref\n${end}\n%%EOF\n`)]);
}

test.beforeEach(t => t.mock.method(console, 'error', () => {}));

test('a page read only in part, as its data is damaged, keeps what was read and is reported', async () => {
    const sound = buildPdf(pagesNamed(3));
    const content = Buffer.from(`${'q Q\n'.repeat(300)}BT /T 12 Tf 1 0 0 1 72 700 Tm (Okunan) Tj ET\n${Array.from({ length: 4000 }, (_, i) => `${i * 7919 % 997} w`).join('\n')}`);
    const packed = zlib.deflateSync(content);
    const cut = packed.subarray(0, Math.round(packed.length * 0.6));
    const cases = {
        'a compressed stream that ends early': revise(sound, {
            [contentOf(sound, 1)]: Buffer.concat([Buffer.from(`<< /Filter /FlateDecode /Length ${cut.length} >>\nstream\n`), cut, Buffer.from('\nendstream')])
        }),
        'text that never ends': buildPdf([page('Bir'), page('Okunan').raw('BT /T 12 Tf <4142'), page('Üç')]),
        'operators that don\'t exist': buildPdf([page('Bir'), page('Okunan').raw('12 34 c 5 x#z'), page('Üç')])
    };
    for (const [name, pdf] of Object.entries(cases)) {
        const { parsed, content: text } = await convertPdf(pdf);
        assert.deepEqual(pagesOf(parsed, 'pdfDamagedPages'), [2], name);
        assert.ok(text.includes('Okunan'), name);
        assert.deepEqual(pagesOf(parsed, 'pdfLostPages'), [], name);
    }
    assert.deepEqual(pagesOf((await convertPdf(sound)).parsed, 'pdfDamagedPages'), []);
});

test('a page whose content isn\'t in the file is a lost page, a blank one isn\'t', async () => {
    const pdf = buildPdf([page('Bir'), page('Eksik'), page('Üç')]);
    const missing = patch(pdf, `/Contents ${contentOf(pdf, 1)} 0 R`, '/Contents 99 0 R');
    const { parsed } = await convertPdf(missing);
    assert.deepEqual(outline(parsed).filter(Boolean), ['Bir', '|', 'Üç']);
    assert.deepEqual(pagesOf(parsed, 'pdfLostPages'), [2]);
    assert.ok(!(await convertPdf(buildPdf([page('Bir'), new PdfPage(), page('Üç')]))).codes.includes('pdfLostPages'));
    const only = buildPdf([page('Tek')]);
    await assert.rejects(convertPdf(revise(only, { [kidsOf(only)[0]]: '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 99 0 R >>' })), { code: 'pdfCorrupt' });
});

test('a page with a part of its content not in the file keeps the rest and is reported', async () => {
    const pdf = buildPdf([page('Bir'), page('Okunan'), page('Üç')]);
    const list = second => revise(pdf, {
        190: `[${contentOf(pdf, 1)} 0 R ${second}]`,
        [kidsOf(pdf)[1]]: '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /T 3 0 R >> >> /Contents 190 0 R >>'
    });
    const { parsed } = await convertPdf(list('99 0 R'));
    assert.deepEqual(outline(parsed).filter(Boolean), ['Bir', '|', 'Okunan', '|', 'Üç']);
    assert.deepEqual([pagesOf(parsed, 'pdfDamagedPages'), pagesOf(parsed, 'pdfLostPages')], [[2], []]);
    assert.ok(!(await convertPdf(list(''))).codes.includes('pdfDamagedPages'));
});

test('a form drawn on a page that the file doesn\'t hold is reported', async () => {
    const torn = page('Metin').raw('/Yok Do');
    const pdf = buildPdf([torn], { objects: { F: { dictionary: '/Type /XObject /Subtype /Form /BBox [0 0 100 100]', data: '' } } });
    const { parsed } = await convertPdf(Buffer.from(pdf.toString('latin1').replace(/\/XObject << \/Im \d+ 0 R/, match => match.replace(/\/Im \d+/, id => `/Yok ${'9'.repeat(id.length - 5)}`)), 'latin1'));
    assert.deepEqual(pagesOf(parsed, 'pdfDamagedPages'), [1]);
});

test('a page missing from the page tree loses only itself, wherever it is', async () => {
    const pdf = buildPdf(pagesNamed(5));
    const kids = kidsOf(pdf);
    for (const lost of [0, 2, 4]) {
        for (const other of ['999 0 R', `${contentOf(pdf, 0)} 0 R`, '42', '2 0 R', 'null']) {
            const list = kids.map((kid, i) => (i === lost ? other : `${kid} 0 R`)).join(' ');
            const { parsed } = await convertPdf(revise(pdf, { 2: `<< /Type /Pages /Kids [${list}] /Count 5 >>` }));
            const written = [...'abcde'].filter((_, i) => i !== lost).map(letter => `Sayfa metni ${letter}`);
            assert.deepEqual(outline(parsed).filter(text => text && text !== '|'), written, `${lost} ${other}`);
            assert.deepEqual(pagesOf(parsed, 'pdfLostPages'), [lost + 1], `${lost} ${other}`);
        }
    }
    await assert.rejects(convertPdf(revise(pdf, { 2: '<< /Type /Pages /Kids [900 0 R 901 0 R] /Count 2 >>' })), { code: 'pdfCorrupt' });
});

test('a missing branch of the page tree counts for all its pages', async () => {
    const pdf = buildPdf(pagesNamed(3));
    const [a, b, c] = kidsOf(pdf);
    const { parsed } = await convertPdf(revise(pdf, {
        2: '<< /Type /Pages /Kids [150 0 R 151 0 R 152 0 R] /Count 7 >>',
        150: `<< /Type /Pages /Parent 2 0 R /Kids [${a} 0 R ${b} 0 R] /Count 2 >>`,
        152: `<< /Type /Pages /Parent 2 0 R /Kids [${c} 0 R] /Count 1 >>`
    }));
    assert.deepEqual(outline(parsed).filter(text => text && text !== '|'), ['Sayfa metni a', 'Sayfa metni b', 'Sayfa metni c']);
    assert.deepEqual(pagesOf(parsed, 'pdfLostPages'), [3, 4, 5, 6]);
});

test('where the page tree can\'t be mended, all pages from the missing one on are reported', async () => {
    // A second PDF in the file: its objects can't be told from the first one's
    const pdf = revise(buildPdf(pagesNamed(4)), { 190: '(%PDF-1.4)' });
    const [a, , c, d] = kidsOf(pdf);
    const { parsed } = await convertPdf(revise(pdf, { 2: `<< /Type /Pages /Kids [${a} 0 R 999 0 R ${c} 0 R ${d} 0 R] /Count 4 >>` }));
    assert.deepEqual(outline(parsed).filter(Boolean), ['Sayfa metni a']);
    assert.deepEqual(pagesOf(parsed, 'pdfLostPages'), [2, 3, 4]);
});

test('a page tree that only counts wrong loses nothing and reports nothing', async () => {
    for (const count of [3, 9]) {
        const pdf = buildPdf(pagesNamed(3));
        const { parsed } = await convertPdf(revise(pdf, { 2: `<< /Type /Pages /Kids [${kidsOf(pdf).map(kid => `${kid} 0 R`).join(' ')}] /Count ${count} >>` }));
        assert.equal(outline(parsed).filter(text => text.startsWith('Sayfa')).length, 3, `${count}`);
        assert.deepEqual(pagesOf(parsed, 'pdfLostPages'), [], `${count}`);
    }
});

test('pages a page tree holds beyond its count are noted', async () => {
    const pdf = buildPdf(pagesNamed(5));
    const list = kidsOf(pdf).map(kid => `${kid} 0 R`);
    const { parsed } = await convertPdf(revise(pdf, { 2: `<< /Type /Pages /Kids [${list.join(' ')}] /Count 2 >>` }));
    const note = Array.from(parsed.findings).find(({ code }) => code === 'pdfUncountedPages');
    assert.equal(outline(parsed).filter(text => text.startsWith('Sayfa')).length + (note ? note.count : 0), 5);
    // One page listed twice, and a tree that goes around in a circle
    for (const kids of [[...list, list[0]], [...list, '2 0 R']]) {
        const { codes } = await convertPdf(revise(pdf, { 2: `<< /Type /Pages /Kids [${kids.join(' ')}] /Count ${kids.length} >>` }));
        assert.ok(!codes.includes('pdfUncountedPages'));
    }
});

test('objects packed in streams are read; what can\'t be unpacked is no proof that something is missing', async () => {
    const { PdfFile } = loadConverter();
    const objects = ['<< /Type /Page /Contents 20 0 R >>', '<< /Type /Page /Contents 30 0 R >>', '<< /Type /Page /Contents [21 0 R 31 0 R] >>'];
    let at = 0;
    const index = objects.map((text, i) => { const entry = `${10 + i} ${at}`; at += text.length + 1; return entry; }).join(' ') + ' ';
    const data = zlib.deflateSync(Buffer.from(index + objects.join(' ')));
    const file = packed => Buffer.concat([
        Buffer.from(`%PDF-1.5\n20 0 obj\n<< >>\nendobj\n21 0 obj\n<< >>\nendobj\n5 0 obj\n<< /Type /ObjStm /N 3 /First ${index.length} /Filter /FlateDecode /Length ${packed.length} >>\nstream\r\n`),
        packed, Buffer.from('\nendstream\nendobj\n')
    ]);
    assert.deepEqual([...(await PdfFile.read(file(data))).pagesWithLostContent()], [11, 12]);
    assert.deepEqual([...(await PdfFile.read(file(Buffer.from('not packed at all')))).pagesWithLostContent()], []);
});

test('pdf.js\'s messages stay out of the console while a file is read, and others don\'t', async t => {
    const seen = [];
    const warn = t.mock.method(console, 'warn', message => seen.push(message));
    const during = console.warn;
    await convertPdf(buildPdf([page('Metin').raw('12 c')]), { onPage: () => console.warn('another message') });
    assert.deepEqual(seen, ['another message']);
    assert.equal(console.warn, during, 'given back');
    await assert.rejects(convertPdf(Buffer.from('PDF değil')), { code: 'pdfCorrupt' });
    assert.equal(console.warn, during, 'given back after a failure');
    warn.mock.restore();
});

/** Convert with a browser that can't draw some regions */
async function convertDrawing(pdf, draw) {
    const { PdfParser } = loadConverter();
    const drawn = [];
    const parser = new PdfParser({
        loadLibrary,
        renderRegion: async (library, source, region) => {
            drawn.push({ page: source.pageNumber, dpi: region.dpi });
            return draw(source.pageNumber, region);
        }
    });
    return { drawn, parsed: await parser.parse(pdf) };
}

const scan = () => new PdfPage().image(0, 0, 595.28, 841.89);
const fail = () => { throw new Error('The browser could not encode a picture of the page'); };

test('a page that can\'t be drawn is tried smaller, then reported, and the others are converted', async () => {
    const pdf = buildPdf([page('Bir'), scan(), page('Üç')]);
    const smaller = await convertDrawing(pdf, (number, { dpi }) => (dpi > 80 ? fail() : 'AAAA'));
    assert.deepEqual(smaller.drawn.map(({ dpi }) => dpi), [150, 75]);
    assert.deepEqual(pagesOf(smaller.parsed, 'pdfScannedPages'), [2]);

    const { parsed } = await convertDrawing(pdf, fail);
    assert.deepEqual(outline(parsed).filter(Boolean), ['Bir', '|', 'Üç']);
    assert.deepEqual(pagesOf(parsed, 'pdfLostPages'), [2]);
    assert.deepEqual(pagesOf(parsed, 'pdfScannedPages'), []);
    await assert.rejects(convertDrawing(buildPdf([scan()]), fail), { code: 'pdfTooLarge' });

    const beside = await convertDrawing(buildPdf([page('Metin').image(100, 200, 300, 350)]), fail);
    assert.ok(outline(beside.parsed).includes('Metin'));
    assert.deepEqual(pagesOf(beside.parsed, 'pdfLostPictures'), [1]);
    // More picture data than a document may hold still ends the conversion
    await assert.rejects(convertDrawing(pdf, () => ({ length: 3e8 })), { code: 'pdfTooLarge' });
});

test('nothing is drawn larger than every browser\'s canvas can be', async () => {
    const { PdfParser } = loadConverter();
    const regions = [];
    const parser = new PdfParser({ renderRegion: async (library, source, region) => { regions.push(region); return 'AAAA'; } });
    const boxes = [[14400, 14400], [200, 14400], [595, 842]];
    for (const [x1, y1] of boxes) await parser.drawPicture(null, null, { annotations: {}, rotation: 0, skew: 0 }, { x0: 0, y0: 0, x1, y1 }, 150, { whole: true, isPage: true });
    regions.forEach(({ dpi, box }) => {
        const [width, height] = [box.x1 / 72 * dpi, box.y1 / 72 * dpi];
        assert.ok(Math.max(width, height) <= 8192.01 && width * height <= 4096 * 4096 + 1, `${width} x ${height}`);
    });
    assert.equal(regions[2].dpi, 150, 'an ordinary page keeps its resolution');
});

test('a drawing of very many points doesn\'t lose its page', async () => {
    const points = Array.from({ length: 130000 }, (_, i) => `${100 + i % 397} ${200 + i * 7 % 401} l`);
    const { content, codes } = await convertPdf(buildPdf([page('Planın başlığı').raw(`100 200 m ${points.join('\n')} S`)]));
    assert.ok(content.includes('Planın başlığı'));
    assert.ok(!codes.includes('pdfLostPages'));
});

test('a document of very many lines is measured, and the pitch of a size is worked out once', () => {
    const { PdfParser } = loadConverter();
    const line = i => ({ x0: 72, x1: 500 + i % 3, y: 60 + (i % 50) * 18, size: 12, text: 'satır', words: [{ x0: 72, x1: 100, gap: 0, text: 'satır', chars: [{ text: 'satır', font: { id: 'F' } }] }] });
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
    const parser = new PdfParser();
    parser.findings = new Map();
    const start = process.cpuUsage();
    const tables = parser.tablesOf({ number: 1, width: 595, height: 842, rules, fills: [], chars: [], lines: [], drawings: [], images: [], pictures: [], backdrops: [] });
    // The lines are copied to be joined, and what is read of the copies isn't counted: the time tells
    assert.ok(process.cpuUsage(start).user < 3e6, 'lines compared with all the others');
    assert.ok(read < rules.length * 500, `${read} places read for ${rules.length} lines`);
    assert.equal(tables.length, 1);
    assert.deepEqual(plain(tables[0].xs).map(Math.round), [72, 222, 372]);
});

test('cancelling stops the conversion at any step, also once all pages are read', async () => {
    const pdf = buildPdf(pagesNamed(3));
    let asked = 0;
    await convertPdf(pdf, { isCancelled: () => { asked++; return false; } });
    assert.ok(asked > 3 * 3, 'asked for each page as it is read, its lines laid and its content written');
    for (let at = 1; at <= asked; at++) {
        let count = 0;
        const { parsed } = await convertPdf(pdf, { isCancelled: () => ++count >= at });
        assert.equal(parsed, null, `cancelled at ${at}`);
    }
});

test('a file attached to a place on a page is an attachment, not a remark', async () => {
    const attached = page('Ekler').annotate('/Subtype /FileAttachment /Rect [100 700 120 720] /Contents (Vekaletname) /FS << /Type /Filespec /F (ek-1.docx) >>')
        .annotate('/Subtype /FileAttachment /Rect [100 600 120 620] /Contents (Adsiz ek)');
    const { parsed, codes, drawn } = await convertPdf(buildPdf([attached]));
    const { examples, count } = parsed.findings.find(finding => finding.code === 'pdfAttachments');
    assert.deepEqual([plain(examples), count, pagesOf(parsed, 'pdfAttachments')], [['ek-1.docx', 'Adsiz ek'], 2, [1, 1]]);
    assert.ok(!codes.includes('pdfComments'));
    assert.equal(drawn.length, 0);
});

test('a file protected in a way pdf.js doesn\'t know is refused as that, not as damaged', async () => {
    const locked = buildPdf([page('Metin')], { locked: true });
    await assert.rejects(convertPdf(patch(locked, '/Filter /Standard /V 1', '/Filter /Kurumsal /V 1')), { code: 'pdfProtected' });
    await assert.rejects(convertPdf(patch(locked, '/V 1 /R 2', '/V 9 /R 2')), { code: 'pdfProtected' });
    await assert.rejects(convertPdf(locked), { code: 'pdfEncrypted' });
});

test('blank pages between pages with text are kept, those at the ends aren\'t', async () => {
    const blank = () => new PdfPage();
    const between = await convertPdf(buildPdf([blank(), page('Bir'), blank(), blank(), page('İki'), blank()]));
    assert.deepEqual(outline(between.parsed).filter((text, i, all) => text !== '' || all[i - 1] === '|'), ['Bir', '|', '', '|', '', '|', 'İki']);
    // Before a page written as a picture too
    const scanned = await convertPdf(buildPdf([page('Bir'), blank(), scan()]));
    assert.equal(outline(scanned.parsed).filter(text => text === '|').length, 2);

    // A sentence that would go on over the page doesn't do so across a blank or a lost one
    const full = new PdfPage();
    for (let i = 0; i < 38; i++) full.text(72, 80 + i * 18, 'Bu satır sayfanın sonuna kadar süren uzun bir paragrafın satırıdır ve artık devam');
    const rest = () => new PdfPage().text(72, 80, 'eder ve burada biter.');
    const joined = outline((await convertPdf(buildPdf([full, rest()]))).parsed);
    assert.ok(!joined.includes('|') && joined.some(text => /devam eder ve/.test(text)));
    assert.equal(outline((await convertPdf(buildPdf([full, blank(), rest()]))).parsed).filter(text => text === '|').length, 2);
    const pdf = buildPdf([full, page('Kayıp'), rest()]);
    const lost = await convertPdf(patch(pdf, `/Contents ${contentOf(pdf, 1)} 0 R`, '/Contents 99 0 R'));
    assert.ok(outline(lost.parsed).includes('eder ve burada biter.'));
});
