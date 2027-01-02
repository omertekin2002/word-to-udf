const { test } = require('node:test');
const assert = require('node:assert/strict');
const { assertOffsetsInBounds, loadConverter } = require('./helpers');
const { PdfPage, buildPdf, compositeFont, convertPdf, numbersOf, numberOf, widthOf } = require('./helpers/pdf');

// Which letter, in which font, color and size, each code of a PDF shows: what the page shows is
// written, and what the PDF doesn't identify is drawn or reported, never guessed

const SENTENCE = 'Davacı vekili olarak sözleşmenin feshini ve bedelin ödenmesini talep ederiz.';
const REPLY = 'Davalı taraf ise bütün iddiaları reddetmiştir.';

const plain = value => JSON.parse(JSON.stringify(value));
const textOf = paragraph => paragraph.runs.map(run => (run.type === 'tab' ? '→' : run.type === 'image' ? '[image]' : run.text)).join('');
const texts = ({ parsed }) => Array.from(parsed.elements, element => (element.type === 'paragraph' ? textOf(element) : `<${element.type}>`)).filter(text => text !== '');
const runsWith = ({ parsed }, text) => Array.from(parsed.elements).flatMap(element => Array.from(element.runs || [])).filter(run => run.text && run.text.includes(text));
const runWith = (result, text) => {
    const [run] = runsWith(result, text);
    assert.ok(run, `no run holds ${text}: ${texts(result).join(' | ')}`);
    return run;
};
const examples = ({ parsed }, code) => {
    const found = plain(parsed.findings.find(finding => finding.code === code) || null);
    return found && (found.occurrences || []).map(({ example }) => example);
};
const convert = async (page, options) => {
    const result = await convertPdf(buildPdf([].concat(page), options));
    if (texts(result).length > 0) assertOffsetsInBounds(result);
    return result;
};
/** The map of a font that numbers its glyphs, for a text's letters; `without` are left out of it */
const mapOf = (text, without = '') => Object.fromEntries(Array.from(new Set(text)).filter(char => !without.includes(char)).map(char => [numberOf(char), char]));
const narrowSpace = { [numberOf(' ')]: 250 };

test('a line with letters its font doesn\'t identify is drawn, and the lines beside it stay text', async () => {
    const { font, objects } = compositeFont(mapOf(`${SENTENCE}${REPLY}Bedel`, 'ş'), { widths: narrowSpace });
    const page = new PdfPage().codes(72, 100, numbersOf(REPLY.replace('reddetmiştir', 'reddeder')))
        .codes(72, 160, numbersOf(SENTENCE)).codes(72, 220, numbersOf('Bedel ödenmelidir.'));
    const result = await convert(page, { fonts: { C: font }, objects });
    assert.deepEqual(texts(result), ['Davalı taraf ise bütün iddiaları reddeder.', '[image]', 'Bedel ödenmelidir.']);
    assert.ok(result.codes.includes('pdfUnreadableLines'));
    const [{ box: region }] = result.drawn;
    assert.ok(region.x0 <= 72 && region.x1 >= 72 + 70 * 6 && region.y0 < 152 && region.y1 > 162, JSON.stringify(region));
});

test('a font without a map isn\'t read by its glyph numbers', async () => {
    const body = compositeFont(mapOf(SENTENCE), { widths: narrowSpace });
    const heading = compositeFont(null, { name: 'OrnekKalin', widths: narrowSpace });
    const page = new PdfPage().codes(200, 80, numbersOf('DAVA DİLEKÇESİ'), { font: 'N' }).codes(72, 130, numbersOf(SENTENCE)).codes(72, 190, numbersOf(SENTENCE));
    const result = await convert(page, { fonts: { C: body.font, N: heading.font }, objects: body.objects });
    assert.deepEqual(texts(result), ['[image]', SENTENCE, SENTENCE]);
    assert.ok(result.codes.includes('pdfUnreadableLines'));
});

test('a page mostly in letters nothing identifies is drawn whole', async () => {
    const { font } = compositeFont(null, { widths: narrowSpace });
    const page = new PdfPage();
    for (let i = 0; i < 6; i++) page.codes(72, 100 + i * 40, numbersOf(SENTENCE));
    const result = await convert(page, { fonts: { C: font } });
    assert.deepEqual(texts(result), ['[image]']);
    assert.ok(result.codes.includes('pdfUnreadableText'));
});

test('a font without a map whose codes are Unicode is read', async () => {
    const codes = Array.from(SENTENCE, char => char.codePointAt(0));
    const { font } = compositeFont(null, { widths: { 32: 250 } });
    const result = await convert(new PdfPage().codes(72, 100, codes), { fonts: { C: font } });
    assert.deepEqual(texts(result), [SENTENCE]);
    assert.deepEqual(result.codes, ['pdfLayout']);
});

test('spaces the font maps to nothing, or to a control character, are spaces', async () => {
    const text = 'Bu iş bu gün en geç on iki ay ile üç yıl';
    for (const space of [null, '\u0003', '\0']) {
        const map = mapOf(text, ' ');
        if (space !== null) map[numberOf(' ')] = space;
        const { font, objects } = compositeFont(map, { widths: narrowSpace });
        const result = await convert(new PdfPage().codes(72, 100, numbersOf(text)), { fonts: { C: font }, objects });
        assert.deepEqual(texts(result), [text]);
        assert.deepEqual(result.codes, ['pdfLayout']);
    }
});

test('a hyphen named U+00AD is a hyphen where the page shows it', async () => {
    const text = 'Esas No: 2024/123-456 ve e-imza, 10-15 gün';
    const { font, objects } = compositeFont({ ...mapOf(text), [numberOf('-')]: '\u00AD' }, { widths: narrowSpace });
    const result = await convert(new PdfPage().codes(72, 100, numbersOf(text)), { fonts: { C: font }, objects });
    assert.deepEqual(texts(result), [text]);
});

test('a soft hyphen splits a word at the end of a line where its font has a hyphen of its own too', async () => {
    const first = 'belirtmek ve tedir sözleri ile e-imza burada geçer ve kurul bunu belirtmek\u00AD';
    const second = 'tedir ve bu satır da sayfanın sonuna kadar gider ve orada biter, sonra';
    const read = async soft => {
        const { font, objects } = compositeFont({ ...mapOf(first + second), ...(soft ? {} : { [numberOf('-')]: '\u00AD' }) }, { widths: narrowSpace });
        const page = new PdfPage().codes(72, 100, numbersOf(first)).codes(72, 114, numbersOf(second));
        return texts(await convert(page, { fonts: { C: font }, objects })).join(' ');
    };
    assert.match(await read(true), /e-imza .* belirtmektedir ve/);
    // Its only hyphen is no sign of a split word
    assert.match(await read(false), /e-imza .* belirtmek-tedir ve/);
});

test('a space that a leader\'s first dot nearly covers stays', async () => {
    const page = new PdfPage().text(72, 100, 'GÖREVLER ');
    const result = await convert(page.text(72 + widthOf('GÖREVLER', 12) + 0.2, 100, '....................'));
    assert.deepEqual(texts(result), ['GÖREVLER ....................']);
});

test('a character XML can\'t hold is left out and reported', async () => {
    const { font, objects } = compositeFont({ ...mapOf(SENTENCE), 9: '\uFFFE' }, { widths: narrowSpace });
    const page = new PdfPage().codes(72, 100, [9]).codes(90, 100, numbersOf(SENTENCE));
    const result = await convert(page, { fonts: { C: font }, objects });
    assert.doesNotMatch(result.xml, /[\uFFFE\uFFFF]/);
    assert.ok(texts(result)[0].endsWith(SENTENCE));
    assert.ok(result.codes.includes('pdfSymbols'));
});

test('ZapfDingbats codes are the marks they draw, in the line\'s format', async () => {
    const zapf = { fonts: { Z: '<< /Type /Font /Subtype /Type1 /BaseFont /ZapfDingbats >>' } };
    const marked = hasBoxes => {
        const page = new PdfPage();
        [['4', 'Kabul'], ['8', 'Ret'], ['l', 'Madde'], ['n', 'Kare']].forEach(([code, text], i) => {
            const y = 100 + i * 30;
            if (hasBoxes) page.line(71, y - 11, 81, y - 11).line(71, y + 1, 81, y + 1).line(71, y - 11, 71, y + 1).line(81, y - 11, 81, y + 1);
            // A little above the line, as form fields are
            page.codes(72, y - 2, [code.charCodeAt(0)], { font: 'Z', size: 9, bytes: 1 }).text(90, y, text);
        });
        return page;
    };
    const isPlain = (result, marks) => {
        for (const mark of marks) {
            const run = runWith(result, mark);
            assert.ok(!run.superscript && !run.underline, `${mark} ${JSON.stringify(run)}`);
        }
    };
    const alone = await convert(marked(false), zapf);
    assert.match(alone.content, /✔\s*Kabul[^]*✘\s*Ret[^]*●\s*Madde[^]*■\s*Kare/);
    isPlain(alone, '✔✘●■');
    // In a drawn box, the mark and its box are one character
    const boxed = await convert(marked(true), zapf);
    assert.match(boxed.content, /☑\s*Kabul[^]*☒\s*Ret[^]*☒\s*Madde[^]*☒\s*Kare/);
    isPlain(boxed, '☑☒');
});

test('an icon font\'s private codes aren\'t read as Wingdings', async () => {
    const icons = compositeFont({ 5: '\uF095', 6: '\uF0E0' }, { name: 'FontAwesome', widths: { 5: 1000, 6: 1000 } });
    const page = new PdfPage().codes(72, 100, [5], { font: 'N' }).text(90, 100, '0212 000 00 00').codes(72, 120, [6], { font: 'N' }).text(90, 120, 'bilgi@ornek.example');
    const result = await convert(page, { fonts: { N: icons.font }, objects: icons.objects });
    assert.deepEqual(texts(result), ['0212 000 00 00', 'bilgi@ornek.example']);
    assert.ok(result.codes.includes('pdfSymbols'));
});

test('double letters of condensed text are both written, and copies drawn for bold are one', async () => {
    const page = new PdfPage().draw('BT /H 12 Tf 45 Tz 1 0 0 1 72 740 Tm (Dar ille illet milli elli belli) Tj ET BT 100 Tz ET');
    page.text(72, 160, 'Kalin yazi').text(72.3, 160, 'Kalin yazi');
    const narrow = '/Widths [' + Array.from({ length: 224 }, (_, i) => ('il'.includes(String.fromCharCode(32 + i)) ? 222 : i ? 500 : 278)).join(' ') + ']';
    const result = await convert(page, { fonts: { H: `<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /FirstChar 32 /LastChar 255 ${narrow} /Encoding /WinAnsiEncoding >>` } });
    assert.deepEqual(texts(result), ['Dar ille illet milli elli belli', 'Kalin yazi']);
    assert.ok(!runWith(result, 'ille').bold);
    assert.equal(runWith(result, 'Kalin yazi').bold, true);
});

const GRADIENT = '/Pattern << /Gr << /PatternType 2 /Shading << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 600 0] /Extend [true true] ' +
    '/Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 1 >> >> >> /Ti @tile >> /ExtGState << /Mask << /SMask << /S /Alpha /G @mask >> >> /Off << /SMask /None >> /Pale << /ca 0.2 >> >>';
const FONT_H = '/Resources << /Font << /H << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>';
const painted = {
    resources: GRADIENT,
    objects: {
        tile: { dictionary: `/PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 400 40] /XStep 400 /YStep 40 ${FONT_H}`, data: 'BT /H 14 Tf 10 14 Td (DESEN BASLIK) Tj ET' },
        mask: { dictionary: `/Type /XObject /Subtype /Form /BBox [0 0 600 850] /Group << /S /Transparency /CS /DeviceGray >> ${FONT_H}`, data: 'BT /H 24 Tf 72 700 Td (MASKE BASLIK) Tj ET' }
    }
};

test('a heading seen through a clip, a mask or a pattern is written', async () => {
    const after = page => page.text(72, 300, 'Alttaki paragraf');
    const cases = {
        'KIRPMA BASLIK': 'q BT /H 24 Tf 7 Tr 72 700 Td (KIRPMA BASLIK) Tj ET 1 0 0 rg 60 690 400 40 re f Q',
        'GECIS BASLIK': 'q BT /H 24 Tf 7 Tr 72 700 Td (GECIS BASLIK) Tj ET /Sh sh Q',
        'MASKE BASLIK': 'q /Mask gs 1 0 0 rg 60 690 400 40 re f Q',
        'DESEN BASLIK': 'q /Pattern cs /Ti scn 0 680 400 40 re f Q'
    };
    for (const [text, operators] of Object.entries(cases)) {
        const result = await convert(after(new PdfPage().draw(operators)), painted);
        assert.deepEqual(texts(result), [text, 'Alttaki paragraf']);
        assert.deepEqual(result.codes, ['pdfLayout']);
    }
    const clipped = await convert(new PdfPage().draw(cases['KIRPMA BASLIK']), painted);
    assert.equal(runWith(clipped, 'KIRPMA').color.toUpperCase(), '#FF0000');
});

test('a heading, a pattern\'s text and vertical text covered later are written nowhere', async () => {
    const cover = 'q 0 0 0 rg 0 660 595 80 re f Q';
    const repeating = painted.objects.tile.dictionary.replace('/XStep 400', '/XStep 150');
    const cases = [
        ['q BT /H 24 Tf 7 Tr 72 700 Td (GIZLI) Tj ET 1 0 0 rg 60 690 400 40 re f Q', painted],
        ['q /Mask gs 1 0 0 rg 60 690 400 40 re f Q', painted],
        ['q /Pattern cs /Ti scn 0 680 400 40 re f Q', painted],
        ['q /Pattern cs /Ti scn 0 680 595 40 re f Q', { ...painted, objects: { ...painted.objects, tile: { ...painted.objects.tile, dictionary: repeating } } }]
    ];
    for (const [operators, options] of cases) {
        const result = await convert(new PdfPage().draw(operators).draw(cover).text(72, 300, 'Alttaki paragraf'), options);
        assert.doesNotMatch(JSON.stringify([result.content, result.parsed.findings]), /GIZLI|BASLIK/, operators);
        assert.ok(result.codes.includes('pdfCoveredText'), operators);
    }
    const vertical = compositeFont(mapOf('GİZLİ'), { encoding: '/Identity-V', more: '/DW2 [880 -1000]' });
    const page = new PdfPage().codes(300, 100, numbersOf('GİZLİ')).text(72, 300, 'Alttaki paragraf');
    const options = { fonts: { C: vertical.font }, objects: vertical.objects };
    assert.ok((await convert(page, options)).codes.includes('pdfRotatedText'));
    const covered = await convert(page.fill(285, 90, 315, 180, '0 0 0'), options);
    assert.doesNotMatch(JSON.stringify([covered.content, covered.parsed.findings]), /GİZLİ/);
    assert.ok(covered.codes.includes('pdfCoveredText'));
});

test('a page read level has its lines drawn level too, and a bar on it still hides what is under it', async () => {
    const { font, objects } = compositeFont(mapOf(SENTENCE, 'ş'), { widths: narrowSpace });
    const page = new PdfPage().draw('q 0.9986 -0.0523 0.0523 0.9986 0 0 cm');
    for (let i = 0; i < 4; i++) page.text(72, 120 + i * 24, 'Taraflar bu konuda birbirine yazili bildirimde bulunur.');
    page.text(72, 260, 'Muvekkil Gizli Kisi adina sunulur').fill(120, 248, 176, 264, '0 0 0').codes(72, 300, numbersOf(SENTENCE)).draw('Q');
    const result = await convert(page, { fonts: { C: font }, objects });
    assert.doesNotMatch(JSON.stringify([result.content, result.parsed.findings]), /Gizli/);
    assert.match(result.content, /█/);
    const line = result.drawn.find(({ whole }) => whole);
    assert.ok(Math.abs(line.skew - 3) < 0.2, `turned by ${line.skew}`);
});

test('text clipped to and never painted over stays unseen', async () => {
    const page = new PdfPage().draw('q BT /H 24 Tf 7 Tr 72 700 Td (GORUNMEZ) Tj ET Q 1 0 0 rg 60 690 400 40 re f').text(72, 300, 'Alttaki paragraf');
    assert.doesNotMatch((await convert(page)).content, /GORUNMEZ/);
});

test('a shadow painted through a mask is no highlight', async () => {
    const page = new PdfPage().draw('q /Mask gs 0.55 g 72 738 66 14 re f Q').text(72, 100, 'Golgeli metin');
    const { objects } = painted;
    const result = await convert(page, { resources: GRADIENT, objects: { ...objects, mask: { ...objects.mask, data: '0.5 g 72 738 66 14 re f' } } });
    assert.ok(!runWith(result, 'Golgeli').background);
});

test('text a font can\'t be opened for is reported', async () => {
    const fonts = {
        'a composite font without its descendant': '<< /Type /Font /Subtype /Type0 /BaseFont /Bozuk /Encoding /Identity-H >>',
        'a code table that isn\'t there': compositeFont(null, { name: 'Ornek', encoding: '/UniJIS-UTF16-H' }).font
    };
    for (const [name, font] of Object.entries(fonts)) {
        const page = new PdfPage().text(72, 100, 'Okunan satir').codes(72, 140, [0x41, 0x42, 0x43]);
        const result = await convert(page, { fonts: { C: font } });
        assert.ok(result.codes.includes('pdfMissingText'), name);
        assert.match(result.content, /Okunan satir/);
    }
});

test('text too small to be seen is left out, with a note that doesn\'t quote it', async () => {
    const result = await convert(new PdfPage().text(72, 100, 'Okunan satır').text(72, 120, 'küçük işaret', { size: 0.8 }));
    assert.deepEqual(texts(result), ['Okunan satır']);
    assert.deepEqual(examples(result, 'pdfTinyText'), ['']);
});

test('a space drawn without a width, or covered by the next letter, doesn\'t split a word', async () => {
    const page = new PdfPage();
    // 4 is a space of no width, 5 one the next letter is drawn over
    const word = numbersOf('sözleşme');
    const { font, objects } = compositeFont({ ...mapOf(SENTENCE), 4: ' ', 5: ' ' }, { widths: { ...narrowSpace, 4: 0, 5: 250 } });
    page.codes(72, 100, [...word.slice(0, 4), 4, ...word.slice(4), numberOf(' '), ...numbersOf('feshi')]);
    page.codes(72, 140, [...numbersOf('beda'), 5]).codes(96, 140, numbersOf('va'));
    const result = await convert(page, { fonts: { C: font }, objects });
    assert.deepEqual(texts(result), ['sözleşme feshi', 'bedava']);
});

test('brackets around Hebrew and Arabic open and close as the page shows them', async () => {
    // Written by position: a browser names the brackets by how they look
    for (const [drawn, name] of [['(', 'by shape'], [')', 'by meaning']]) {
        const page = new PdfPage();
        const other = drawn === '(' ? ')' : '(';
        const visual = `.גבא ${drawn}125 דג${other} בא`;
        page.right(520, 100, visual);
        const result = await convert(page);
        assert.deepEqual(texts(result), ['אב (גד 125) אבג.'], name);
    }
});

test('a Turkish sentence with a foreign name keeps its order on a page in Hebrew', async () => {
    const page = new PdfPage();
    for (let i = 0; i < 4; i++) page.right(520, 100 + i * 18, '.גבא דג בא גבאד בא גבא');
    page.text(72, 220, 'Müvekkil בא adlı kişi, 12/05/2024 tarihinde geldi.');
    const result = await convert(page);
    assert.ok(texts(result).includes('Müvekkil אב adlı kişi, 12/05/2024 tarihinde geldi.'), texts(result).join(' | '));
});

/** A Type 3 font whose letters are drawn by the test, at the scale of its matrix */
const typeThree = (letters, { scale, box, draw, width }) => {
    const codes = Array.from(letters, char => char.charCodeAt(0));
    const [first, last] = [Math.min(...codes), Math.max(...codes)];
    const widths = Array.from({ length: last - first + 1 }, () => width);
    return {
        font: `<< /Type /Font /Subtype /Type3 /FontBBox [${box.join(' ')}] /FontMatrix [${scale} 0 0 ${scale} 0 0] /FirstChar ${first} /LastChar ${last} /Widths [${widths.join(' ')}] ` +
            `/Encoding << /Type /Encoding /Differences [${codes.map((code, i) => `${code} /${/\d/.test(letters[i]) ? ['zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine'][letters[i]] : letters[i]}`).join(' ')}] >> ` +
            `/CharProcs << ${codes.map((code, i) => `/${/\d/.test(letters[i]) ? ['zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine'][letters[i]] : letters[i]} @glyph${i}`).join(' ')} >> /Resources << >> >>`,
        objects: Object.fromEntries(codes.map((code, i) => [`glyph${i}`, { dictionary: '', data: draw(i) }]))
    };
};

test('letters a font draws itself have the size they are set in, whatever its box says', async () => {
    for (const box of [[0, 0, 0, 0], [-500, -900, 3000, 2600]]) {
        const { font, objects } = typeThree('abdeklmnt', { scale: 0.001, box, width: 500, draw: () => '500 0 d0 50 0 400 600 re f' });
        const page = new PdfPage().codes(72, 100, Array.from('metnetken', char => char.charCodeAt(0)).filter(code => code !== 0), { font: 'Y', bytes: 1 });
        const result = await convert(page, { fonts: { Y: font }, objects });
        assert.equal(runWith(result, 'metnetken').fontSize, 12);
    }
});

test('a barcode set in a font is a picture, and its number is in the note', async () => {
    const draw = i => `600 0 d0 0 0 ${40 + i * 10} 1000 re 200 0 60 1000 re 420 0 40 1000 re f`;
    const { font, objects } = typeThree('0123456789', { scale: 0.001, box: [0, 0, 600, 1000], width: 600, draw });
    const page = new PdfPage().text(72, 100, 'Üst satır').codes(100, 200, Array.from('2026001234', char => char.charCodeAt(0)), { font: 'Y', size: 30, bytes: 1 }).text(72, 300, 'Alt satır');
    const result = await convert(page, { fonts: { Y: font }, objects });
    assert.deepEqual(texts(result), ['Üst satır', '[image]', 'Alt satır']);
    assert.deepEqual(examples(result, 'pdfBarcodes'), ['2026001234']);
});

test('embossed text has the color of its letters, not of their highlight', async () => {
    const page = new PdfPage().text(72.6, 100.6, 'Kabartma', { color: '0.5 0.5 0.5' }).text(71.4, 99.4, 'Kabartma', { color: '1 1 1' }).text(72, 100, 'Kabartma', { color: '1 0 0' });
    page.text(72, 140, 'Oyma', { color: '0.5 0.5 0.5' }).text(72.6, 140.6, 'Oyma', { color: '1 1 1' });
    const result = await convert(page);
    assert.deepEqual(texts(result), ['Kabartma', 'Oyma']);
    assert.deepEqual([runWith(result, 'Kabartma').color, runWith(result, 'Oyma').color].map(color => color.toUpperCase()), ['#FF0000', '#808080']);
});

test('half transparent text is as pale as the page shows it', async () => {
    const result = await convert(new PdfPage().draw('q /Pale gs').text(72, 100, 'Yarı saydam').draw('Q').text(72, 140, 'Düz metin'), painted);
    assert.equal(runWith(result, 'Yarı').color.toUpperCase(), '#CCCCCC');
    assert.ok(!runWith(result, 'Düz').color);
});

test('dark grey and navy are colors; the blacks of a printer aren\'t', async () => {
    const page = new PdfPage().text(72, 100, 'gri', { color: '0.2 0.2 0.2' }).text(72, 130, 'lacivert', { color: '0 0 0.251' })
        .text(72, 160, 'siyah', { color: '0.137 0.122 0.125' }).draw('q 0 0 0 1 k BT /T 12 Tf 72 650 Td (baski) Tj ET Q');
    const result = await convert(page);
    assert.deepEqual(['gri', 'lacivert'].map(text => runWith(result, text).color.toUpperCase()), ['#333333', '#000040']);
    for (const text of ['siyah', 'baski']) assert.ok(!runWith(result, text).color, text);
});

test('accents drawn on their own are put on their letter', async () => {
    const map = mapOf('Başvuru dağ gibi İzmir', 'şğİ');
    Object.assign(map, { [numberOf('s')]: 's', [numberOf('g')]: 'g', [numberOf('I')]: 'I', 200: '\u00B8', 201: '\u02D8', 202: '\u0327', 203: '\u0306', 204: '\u0307' });
    const { font, objects } = compositeFont(map, { widths: { ...narrowSpace, 200: 300, 201: 300, 202: 0, 203: 0, 204: 0 } });
    // As TeX does: the accent, back by its width and the difference, then the letter over it
    const hex = codes => `<${codes.map(code => code.toString(16).padStart(4, '0')).join('')}>`;
    const tex = `BT /C 12 Tf 72 740 Td [${hex(numbersOf('Ba'))} -100 ${hex([200])} 400 ${hex(numbersOf('svuru da'))} -100 ${hex([201])} 400 ${hex(numbersOf('g gibi'))}] TJ ET`;
    // A combining mark of no width after its letter, drawn back over it
    const combining = `BT /C 12 Tf 72 700 Td [${hex(numbersOf('I'))} 250 ${hex([204])} -250 ${hex(numbersOf('zmir das'))} 250 ${hex([202])} -250 ${hex(numbersOf('dag'))} 250 ${hex([203])}] TJ ET`;
    const result = await convert(new PdfPage().draw(tex).draw(combining), { fonts: { C: font }, objects });
    assert.deepEqual(texts(result), ['Başvuru dağ gibi', 'İzmir daşdağ']);
});

test('Turkish letters read by another code page are put right and reported', async () => {
    const bytes = { 'ğ': 0xDB, 'İ': 0xDC, 'ı': 0xDD, 'Ş': 0xDE, 'ş': 0xDF, 'ü': 0x9F, 'ö': 0x9A, 'ç': 0x8D };
    const codes = text => Array.from(text, char => bytes[char] || char.charCodeAt(0));
    const font = '<< /Type /Font /Subtype /Type1 /BaseFont /Times-Roman /Encoding /MacRomanEncoding >>';
    const page = new PdfPage().codes(72, 100, codes('Şirketin yükümlülüğü yerine getirilmemiş'), { bytes: 1 }).codes(72, 140, codes('İhtarname davacı tarafından çekilmiş'), { bytes: 1 });
    const result = await convert(page, { fonts: { C: font } });
    assert.deepEqual(texts(result), ['Şirketin yükümlülüğü yerine getirilmemiş', 'İhtarname davacı tarafından çekilmiş']);
    assert.ok(result.codes.includes('pdfTurkishLetters'));
});

test('a font with some right Turkish letters has its wrong ones put right in Turkish words', async () => {
    const encoding = '/Encoding << /Type /Encoding /BaseEncoding /WinAnsiEncoding /Differences [222 /Scedilla 254 /scedilla] >>';
    const font = `<< /Type /Font /Subtype /Type1 /BaseFont /Times-Roman ${encoding} >>`;
    const codes = text => Array.from(text, char => ({ 'ş': 254, 'Ş': 222, 'ı': 253, 'ğ': 240, 'İ': 221 })[char] || char.charCodeAt(0));
    const text = 'Davacı, sözleşmenin feshedildiğini ve şirketin yükümlülüğünü bildirmiştir.';
    const result = await convert(new PdfPage().codes(72, 100, codes(text), { bytes: 1 }), { fonts: { C: font } });
    assert.deepEqual(texts(result), [text]);
    assert.ok(result.codes.includes('pdfTurkishLetters'));
});

test('vertical text is quoted from its top to its bottom', async () => {
    const text = '東京都千代田区';
    const { font, objects } = compositeFont(Object.fromEntries(Array.from(text, (char, i) => [i + 40, char])), { encoding: '/Identity-V', more: '/DW2 [880 -1000]' });
    const page = new PdfPage().text(72, 100, 'Normal satır').codes(400, 200, Array.from(text, (_, i) => i + 40));
    const result = await convert(page, { fonts: { C: font }, objects });
    assert.deepEqual(examples(result, 'pdfRotatedText'), [text]);
});

test('font names are the fonts\' own, and made-up ones are reported', async () => {
    const names = { D: 'DejaVuSerif', P: 'PTSans-Regular', X: 'CMBX12', A: 'TTE1A2B3C0t00' };
    const fonts = Object.fromEntries(Object.entries(names).map(([key, name]) => [key, `<< /Type /Font /Subtype /Type1 /BaseFont /${name} /Encoding /WinAnsiEncoding >>`]));
    const page = new PdfPage();
    Object.keys(names).forEach((font, i) => page.codes(72, 100 + i * 30, Array.from(`yazi${font}`, char => char.charCodeAt(0)), { font, bytes: 1 }));
    const result = await convert(page, { fonts });
    assert.deepEqual(['yaziD', 'yaziP'].map(text => runWith(result, text).fontFamily), ['DejaVu Serif', 'PT Sans']);
    assert.deepEqual([runWith(result, 'yaziX').fontFamily, runWith(result, 'yaziX').bold], ['Times New Roman', true]);
    assert.equal(examples(result, 'pdfFonts').length, 2);
});

test('subscript is written on the line in its size, and reported', async () => {
    const page = new PdfPage().text(72, 100, 'Su H').text(72 + widthOf('Su H', 12), 103, '2', { size: 7 }).text(72 + widthOf('Su H', 12) + 3.5, 100, 'O ve gaz');
    // A word of its own, after a line's
    page.text(72, 140, 'Metin').text(72 + widthOf('Metin ', 12), 143, 'alt', { size: 7 }).text(72 + widthOf('Metin ', 12) + widthOf('alt ', 7), 140, 'devam');
    const result = await convert(page);
    assert.deepEqual(texts(result), ['Su H2O ve gaz', 'Metin alt devam']);
    assert.equal(runWith(result, '2').fontSize, 12);
    assert.deepEqual(examples(result, 'pdfSubscript'), ['H2O', 'alt']);
    assert.ok(runsWith(result, 'alt').every(run => run.fontSize === 12));
});

/** A line of letters of a composite font, each at its own place: [text, width, forward] in thousandths */
const placedLine = (letters, y) => {
    const map = Object.fromEntries(letters.map(([text], i) => [i + 1, text]));
    const { font, objects } = compositeFont(map, { widths: Object.fromEntries(letters.map(([, width], i) => [i + 1, width])) });
    const page = new PdfPage();
    let x = 72;
    letters.forEach(([, , forward], i) => {
        page.codes(x, y, [i + 1]);
        x += forward * 12 / 1000;
    });
    return [page, { fonts: { C: font }, objects }];
};

test('vowel signs with a width of their own don\'t break their word', async () => {
    const result = await convert(...placedLine([['क', 749, 749], ['ा', 226, 226], ['ल', 656, 656], ['ा', 226, 226], ['य', 556, 556]], 100));
    assert.deepEqual(texts(result), ['कालाय']);
});

test('several marks on one letter are written in the order they are drawn', async () => {
    const result = await convert(...placedLine([['ซ', 680, 680], ['ื', 0, -44], ['้', 0, 44], ['อ', 600, 600]], 100));
    assert.deepEqual(texts(result), ['ซื้อ']);
    assert.ok(!result.codes.includes('pdfLetterOrder'));
});

test('scripts whose letters are drawn in another order than written are reported', async () => {
    const result = await convert(...placedLine([['ि', 260, 260], ['द', 500, 500], ['न', 560, 560]], 100));
    assert.deepEqual(examples(result, 'pdfLetterOrder'), ['िदन']);
    const turkish = await convert(new PdfPage().text(72, 100, SENTENCE));
    assert.ok(!turkish.codes.includes('pdfLetterOrder'));
});

test('for more than a letter or two, the letters the page shows are written, whatever text the PDF gives for them', async () => {
    const page = new PdfPage().draw('BT /T 12 Tf 72 740 Td (Toplam ) Tj /Span << /ActualText <FEFF20BA00310035> >> BDC (TL15) Tj EMC ( odenir) Tj ET');
    // An Arabic vowel mark its font doesn't identify, under a letter it does: the file does
    const { font, objects } = compositeFont({ 2: 'م' }, { widths: { 1: 0, 2: 500 } });
    page.draw('/Span << /ActualText <FEFF06450650> >> BDC BT /C 12 Tf 75 700 Td <0001> Tj -3 0 Td <0002> Tj ET EMC');
    const result = await convert(page, { fonts: { C: font }, objects });
    assert.deepEqual(texts(result), ['Toplam TL15 odenir', 'مِ']);
    assert.ok(!result.codes.includes('pdfSymbols'));
});

/** Operators that draw words in font C, each letter by its number; [given, drawn] a stretch the file gives other text for */
const drawWith = (x, y, parts, wrap = given => `/Span << /ActualText ${given} >> BDC`) => {
    const hex = text => `<${numbersOf(text).map(code => code.toString(16).padStart(4, '0')).join('')}>`;
    const utf16 = text => `<FEFF${Array.from(text, char => char.charCodeAt(0).toString(16).padStart(4, '0')).join('')}>`;
    return `BT /C 12 Tf ${x} ${841.89 - y} Td ${parts.map(part => (typeof part === 'string' ? `${hex(part)} Tj`
        : `${wrap(part[0].startsWith('(') ? part[0] : utf16(part[0]))} ${hex(part[1])} Tj EMC`)).join(' ')} ET`;
};

test('where the PDF says which of the characters a glyph is shared by it means, that one is written', async () => {
    // One glyph for o and ö, one for ş and ș, an accent of its own, and an f the map calls "fl"
    const map = { ...mapOf('Sk. N:12müvelitaşrgouf '), [numberOf('o')]: 'ö', [numberOf('ş')]: 'ș', [numberOf('f')]: 'fl' };
    delete map[numberOf('(')];
    const { font, objects } = compositeFont(map, { widths: { ...narrowSpace, [numberOf('^')]: 0 } });
    const parts = ['S', ['o', 'o'], 'k. N', ['o', 'o'], ': 12 m', ['ü', 'u^'], 'vekil ', ['ş', 'ş'], 'irke', 'ti g', ['ö', 'o'], 'rev', ['(\\()', '('], 'l', ['fl', 'fl'], 'e'];
    const expected = ['Sok. No: 12 müvekil şirketi görev(lfle'];
    const wrote = async (page, more = {}) => {
        const result = await convert(page, { fonts: { C: font }, ...more, objects: { ...objects, ...more.objects } });
        assert.ok(!result.codes.includes('pdfSymbols') && !result.codes.includes('pdfUnreadableLines'), result.codes.join(' '));
        return texts(result);
    };
    assert.deepEqual(await wrote(new PdfPage().draw(drawWith(72, 100, parts))), expected);
    // In a form, after a stretch of the document's structure and a picture's own bytes, and by name
    const form = { dictionary: '/Type /XObject /Subtype /Form /BBox [0 0 596 842]', data: drawWith(72, 100, parts) };
    const page = new PdfPage().draw('/P << /MCID 0 >> BDC q 9 0 0 9 300 20 cm BI /W 1 /H 1 /BPC 8 /CS /G ID ( EI Q EMC /Fm Do');
    assert.deepEqual(await wrote(page, { objects: { form }, resources: '/XObject << /Fm @form >>' }), [...expected, '[image]']);
    const named = new PdfPage().draw(drawWith(72, 100, ['S', ['o', 'o'], 'k. N: 12'], () => '/Span /Shared BDC'));
    assert.deepEqual(await wrote(named, { resources: '/Properties << /Shared << /ActualText (o) >> >>' }), ['Sok. N: 12']);
});

test('the text given for a letter that something covers is written nowhere', async () => {
    const { font, objects } = compositeFont({ ...mapOf('Sk. N:12'), [numberOf('o')]: 'ö' }, { widths: narrowSpace });
    const page = new PdfPage().draw(drawWith(72, 100, ['S', ['q', 'o'], 'k. N: 12'])).fill(77, 85, 85, 105, '0 0 0');
    const result = await convert(page, { fonts: { C: font }, objects });
    assert.ok(!/[qö]/.test(result.content), result.content);
    assert.ok(result.codes.includes('pdfCoveredText'));
});

test('other text given for a glyph that plainly shows something else isn\'t written', async () => {
    const { font, objects } = compositeFont({ ...mapOf('Tutar: █*5a'), [numberOf('А')]: 'А' }, { widths: narrowSpace });
    // Blocks and stars over a number, another digit, another letter; a letter of another script looks the same
    const parts = ['Tutar: ', ['4', '█'], ['8', '█'], ' ', ['9', '*'], ' ', ['6', '5'], ' ', ['b', 'a'], ' ', ['A', 'А']];
    const result = await convert(new PdfPage().draw(drawWith(72, 100, parts)), { fonts: { C: font }, objects });
    assert.deepEqual(texts(result), ['Tutar: ██ * 5 a A']);
});

test('ș and ˮ are ş and ” in a Turkish text whose font shares their glyphs, not in Romanian', async () => {
    const text = 'Davacı “șirket sözleșmeyi” feshetmiștir';
    const write = async (own, map) => {
        const { font, objects } = compositeFont({ ...mapOf(own), ...map }, { widths: narrowSpace });
        return convert(new PdfPage().codes(72, 100, numbersOf(own)), { fonts: { C: font }, objects });
    };
    const result = await write(text, { [numberOf('”')]: '\u02EE' });
    assert.deepEqual(texts(result), ['Davacı “şirket sözleşmeyi” feshetmiştir']);
    assert.ok(examples(result, 'pdfTurkishLetters').includes('ș → ş'));
    assert.deepEqual(texts(await write('Constanța și București, Kadıköy')), ['Constanța și București, Kadıköy']);
});

test('a letter or digit alone that its font doesn\'t identify isn\'t taken for a bullet', async () => {
    const { font, objects } = compositeFont(mapOf(`${SENTENCE}0123456789 gün içinde Adet Bölüm`, '7'), { widths: { ...narrowSpace, 300: 350 } });
    const page = new PdfPage().codes(72, 100, numbersOf('Karar tarihinden 7 gün içinde')).codes(72, 140, numbersOf('7 gün içinde'))
        .codes(72, 180, numbersOf('10 gün')).codes(72, 220, [300]).codes(90, 220, numbersOf('Bölüm'));
    page.table([72, 250, 450], [300, 330, 360], [[], []]).codes(77, 318, numbersOf('Adet')).codes(255, 318, numbersOf('7')).codes(77, 348, numbersOf('Adet')).codes(255, 348, numbersOf('6'));
    const result = await convert(page, { fonts: { C: font }, objects });
    assert.deepEqual(texts(result), ['[image]', '[image]', '10 gün', 'Bölüm', '<table>']);
    assert.equal(result.drawn.length, 3);
    assert.ok(result.codes.includes('pdfSymbols'));
});

test('a letter whose glyph number is a sign isn\'t written as the sign', async () => {
    const { font, objects } = compositeFont(mapOf(`${SENTENCE}Ankara`, 'A'), { widths: narrowSpace });
    const page = new PdfPage().codes(72, 100, numbersOf(SENTENCE)).codes(72, 140, numbersOf('Ankara')).codes(72, 180, numbersOf('A'));
    const result = await convert(page, { fonts: { C: font }, objects });
    assert.deepEqual(texts(result), [SENTENCE, '[image]', '[image]']);
});

test('a font of single bytes with numbers of its own is drawn, and lists of codes in a usual one stay text', async () => {
    const letters = [...new Set(SENTENCE)];
    const own = Array.from(SENTENCE, char => 0x21 + letters.indexOf(char));
    const font = '<< /Type /Font /Subtype /Type1 /BaseFont /TTE1A2B3C0t00 >>';
    const drawn = await convert(new PdfPage().codes(72, 100, own, { font: 'G', bytes: 1 }).text(72, 200, SENTENCE), { fonts: { G: font } });
    assert.deepEqual(texts(drawn), ['[image]', SENTENCE]);
    const list = Array.from({ length: 12 }, (_, i) => `TR${100 + i}-XK${String.fromCharCode(65 + i)}`);
    const page = new PdfPage();
    list.forEach((code, i) => page.text(72, 100 + i * 30, code));
    assert.deepEqual(texts(await convert(page)), list);
});

test('an abbreviation in a font whose codes are Unicode is read', async () => {
    const { font } = compositeFont(null);
    const result = await convert(new PdfPage().codes(72, 100, Array.from('T.C.', char => char.charCodeAt(0))), { fonts: { C: font } });
    assert.deepEqual(texts(result), ['T.C.']);
});

test('codes beyond Unicode don\'t stop the conversion', async () => {
    const { font, objects } = compositeFont({ 1: 'a' });
    const data = '/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapType 2 def 1 begincodespacerange <00000000> <ffffffff> endcodespacerange ' +
        '1 begincidrange <40000041> <40000060> 0 endcidrange endcmap end end';
    const options = { fonts: { C: font.replace('/Identity-H', '@codes') }, objects: { ...objects, codes: { dictionary: '/Type /CMap /CMapName /Kod', data } } };
    const result = await convert(new PdfPage().text(72, 100, 'Okunan satir').codes(72, 140, [0x40000041], { bytes: 4 }), options);
    assert.equal(texts(result)[0], 'Okunan satir');
});

test('text fonts whose names end like an icon font\'s are read', async () => {
    for (const name of ['Lexicon-Regular', 'Rubicon']) {
        const page = new PdfPage().codes(72, 100, Array.from('Dava dilekcesi', char => char.charCodeAt(0)), { font: 'L', bytes: 1 });
        const result = await convert(page, { fonts: { L: `<< /Type /Font /Subtype /Type1 /BaseFont /${name} /Encoding /WinAnsiEncoding >>` } });
        assert.deepEqual(texts(result), ['Dava dilekcesi'], name);
    }
    const icon = compositeFont({ 5: '\uF095' }, { name: 'MaterialIcons-Regular' });
    const result = await convert(new PdfPage().codes(72, 100, [5]).text(90, 100, '0212'), { fonts: { C: icon.font }, objects: icon.objects });
    assert.deepEqual(texts(result), ['0212']);
});

test('spaces hold where a font\'s widths are wrong', async () => {
    const text = 'Davaci vekili olarak bedelin iadesi';
    const font = width => ({ fonts: { H: `<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /FirstChar 32 /LastChar 255 /Widths [${`${width} `.repeat(224)}] /Encoding /WinAnsiEncoding >>` } });
    // Each letter at its own place, half as far apart as the widths say
    const letters = new PdfPage();
    let x = 72;
    for (const char of text) {
        letters.draw(`BT /H 12 Tf 1 0 0 1 ${x} 700 Tm (${char}) Tj ET`);
        x += char === ' ' ? 3 : 6;
    }
    assert.deepEqual(texts(await convert(letters, font(1000))), [text]);
    // Each word at its own place, with the space after it
    const words = new PdfPage();
    x = 72;
    for (const word of text.split(' ')) {
        words.draw(`BT /H 12 Tf 1 0 0 1 ${x} 700 Tm (${word} ) Tj ET`);
        x += word.length * 5.1 + 3;
    }
    assert.deepEqual(texts(await convert(words, font(500))), [text]);
});

test('text a pattern repeats all over a page stays out of its lines, and is quoted in a note', async () => {
    const page = new PdfPage().draw('q /Pattern cs /Ti scn 0 0 595 842 re f Q');
    const lines = Array.from({ length: 30 }, (_, i) => `Satir ${i + 1} bu belgenin kendi metnidir`);
    lines.forEach((line, i) => page.text(72, 60 + i * 24, line));
    const result = await convert(page, { ...painted, objects: { ...painted.objects, tile: { ...painted.objects.tile, dictionary: painted.objects.tile.dictionary.replace('/XStep 400', '/XStep 150') } } });
    assert.deepEqual(texts(result), lines);
    assert.deepEqual(examples(result, 'pdfRotatedText'), ['DESEN BASLIK']);
});

test('a shadow drawn well aside of its text isn\'t written', async () => {
    const page = new PdfPage().text(74.5, 102.5, 'Golgeli Baslik', { color: '0.7 0.7 0.7' }).text(72, 100, 'Golgeli Baslik');
    // The same words again beside and below them are no shadow
    page.text(72, 140, 'aynen').text(105, 140, 'aynen').text(72, 154, 'aynen');
    const result = await convert(page);
    assert.deepEqual(texts(result), ['Golgeli Baslik', 'aynen aynen', 'aynen']);
    assert.ok(!runWith(result, 'Golgeli').color);
});

test('small text a little under its line, as a form is filled in, keeps its size', async () => {
    const result = await convert(new PdfPage().text(72, 100, 'Kimlik No:').text(135, 101.2, '11111111110', { size: 9 }));
    assert.equal(runWith(result, '11111111110').fontSize, 9);
    assert.ok(!result.codes.includes('pdfSubscript'));
});

test('a letter drawn twice in two colors isn\'t bold on a page with a line drawn as a picture', async () => {
    const { font, objects } = compositeFont(mapOf(SENTENCE, 'ş'), { widths: narrowSpace });
    const page = new PdfPage().text(71.6, 99.6, 'Kabartma', { color: '0.7 0.7 0.7' }).text(72, 100, 'Kabartma', { color: '1 0 0' }).codes(72, 140, numbersOf(SENTENCE));
    const result = await convert(page, { fonts: { C: font }, objects });
    assert.deepEqual(texts(result), ['Kabartma', '[image]']);
    assert.ok(!runWith(result, 'Kabartma').bold);
});

/** A font of single bytes that numbers its letters in the order they are used, as LibreOffice's are, and says which is which */
const numberedFont = (letters, { widths = {}, ranges = false } = {}) => {
    const hex = (value, length) => value.toString(16).padStart(length, '0');
    const codes = Array.from(letters, (char, i) => i + 1);
    const unicode = i => hex(letters.charCodeAt(i), 4);
    const rows = ranges ? `1 beginbfrange <01> <${hex(codes.length, 2)}> [${codes.map((_, i) => `<${unicode(i)}>`).join(' ')}] endbfrange`
        : `${codes.length} beginbfchar ${codes.map((code, i) => `<${hex(code, 2)}> <${unicode(i)}>`).join('\n')} endbfchar`;
    const map = `/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapType 2 def 1 begincodespacerange <00> <FF> endcodespacerange ${rows} endcmap end end`;
    return {
        encode: text => Array.from(text, char => letters.indexOf(char) + 1),
        font: `<< /Type /Font /Subtype /TrueType /BaseFont /BAAAAA+Ornek /FirstChar 1 /LastChar ${codes.length} /Widths [${Array.from(letters, char => widths[char] || (char === ' ' ? 250 : 500)).join(' ')}] ` +
            `/FontDescriptor << /Type /FontDescriptor /FontName /BAAAAA+Ornek /Flags 4 /FontBBox [0 -200 1000 800] /ItalicAngle 0 /Ascent 800 /Descent -200 /CapHeight 700 /StemV 80 >> /ToUnicode @map >>`,
        objects: { map: { dictionary: '', data: map } }
    };
};

test('a digit whose number in its font is its own code is read, whatever the digits\' widths', async () => {
    const [first, second] = ['Esas no: 6. Dava, 6098 sayılı Kanun uyarınca açılmıştır.', 'Dava değeri 16.350,46 TL olarak gösterilmiştir.'];
    const others = [...new Set(`${first}${second}ABCÇEFGĞHIİJMNOÖPRSŞUÜVYZbfhjkpüvz`)].filter(char => char !== '6').join('');
    const letters = `${others.slice(0, 0x35)}6${others.slice(0x35)}`;
    assert.equal(letters.indexOf('6') + 1, 0x36);
    for (const ranges of [false, true]) {
        const { font, objects, encode } = numberedFont(letters, { ranges, widths: { 0: 520, 1: 362, 3: 480, 4: 510, 5: 470, 6: 500, 8: 515, 9: 495 } });
        const page = new PdfPage().codes(72, 100, encode(first), { bytes: 1 }).codes(72, 140, encode(second), { bytes: 1 });
        const result = await convert(page, { fonts: { C: font }, objects });
        assert.deepEqual(texts(result), [first, second]);
        assert.deepEqual(result.codes, ['pdfLayout']);
    }
});

test('letters nothing identifies are told on every page, wherever the font shows it', async () => {
    const map = compositeFont(mapOf(SENTENCE, 'şi'), { widths: narrowSpace });
    const mapped = await convert([new PdfPage().codes(72, 100, numbersOf('eşi')), new PdfPage().codes(72, 100, numbersOf(SENTENCE))], { fonts: { C: map.font }, objects: map.objects });
    assert.deepEqual(texts(mapped), ['[image]', '<pageBreak>', '[image]']);

    // A font without any map, of which the first page has too little to tell
    const letters = [...new Set(SENTENCE)];
    const own = text => Array.from(text, char => 0x21 + letters.indexOf(char));
    const pages = [new PdfPage().text(72, 60, REPLY).codes(72, 100, own('vekil'), { font: 'G', bytes: 1 }), new PdfPage().codes(72, 100, own(SENTENCE), { font: 'G', bytes: 1 }).text(72, 200, REPLY)];
    const garbled = await convert(pages, { fonts: { G: '<< /Type /Font /Subtype /Type1 /BaseFont /TTE1A2B3C0t00 >>' } });
    assert.deepEqual(texts(garbled), [REPLY, '[image]', '<pageBreak>', '[image]', REPLY]);
    assert.equal(garbled.parsed.findings.find(({ code }) => code === 'pdfUnreadableLines').count, 2);
});

const WINDOWS = { '€': 0x80, '…': 0x85, '‘': 0x91, '’': 0x92, '“': 0x93, '”': 0x94, '•': 0x95, '–': 0x96 };
const windowsCodes = text => Array.from(text, char => WINDOWS[char] || char.codePointAt(0));
/** A font as Ghostscript leaves Word's: nothing in the file says which letters its codes are */
const undeclared = (type = 'TrueType', encoding = '') => `<< /Type /Font /Subtype /${type} /BaseFont /ABCDEF+TimesNewRomanPSMT /FirstChar 32 /LastChar 255 /Widths [250 ${'500 '.repeat(223)}] ${encoding} ` +
    '/FontDescriptor << /Type /FontDescriptor /FontName /ABCDEF+TimesNewRomanPSMT /Flags 4 /FontBBox [0 -200 1000 800] /ItalicAngle 0 /Ascent 800 /Descent -200 /CapHeight 700 /StemV 80 >> >>';

test('signs and letters of a font the file says nothing of are read as Windows has them', async () => {
    const lines = ['Kanunu’nun 344. maddesi “kira bedeli” hâkim – 5237 sayılı…'.replace(/ı/g, 'i'), 'ÇAĞLAYAN'.replace('Ğ', 'G'), '€ 1.500,00 ve 18° ile %½, 20 m² • § 12 «ek» 2 × 4'];
    for (const line of lines) {
        const result = await convert(new PdfPage().codes(72, 100, windowsCodes(line), { bytes: 1 }), { fonts: { C: undeclared() } });
        assert.deepEqual(texts(result), [line]);
        assert.ok(result.codes.includes('pdfTurkishLetters'));
    }
    // Names no word list has, and signs beside letters
    const turkish = { 'ğ': 0xF0, 'ı': 0xFD, 'ş': 0xFE, 'Ş': 0xDE };
    for (const line of ['Şükrü Işık – Ağrı', '“Kiracı”nın Ankara–Mersin yolu dava…ve sonrası']) {
        const codes = windowsCodes(line).map((code, i) => turkish[line[i]] || code);
        assert.deepEqual(texts(await convert(new PdfPage().codes(72, 100, codes, { bytes: 1 }), { fonts: { C: undeclared() } })), [line]);
    }
});

test('a Macintosh\'s letters stay in a font the file says nothing of', async () => {
    const codes = { 'ü': 0x9F, 'ö': 0x9A, 'Ö': 0x85, 'ç': 0x8D, 'í': 0x92, 'á': 0x87, 'ñ': 0x96, '“': 0xD2, '”': 0xD3 };
    for (const line of ['Bölge Müdürü Gül Öztürk “ölçü”', 'María Compañía está aquí']) {
        const bytes = Array.from(line, char => codes[char] || char.charCodeAt(0));
        const result = await convert(new PdfPage().codes(72, 100, bytes, { bytes: 1 }), { fonts: { C: undeclared() } });
        assert.deepEqual(texts(result), [line]);
        assert.ok(!result.codes.includes('pdfTurkishLetters'));
    }
});

test('signs that stand where no letter can show the code page where the font names a wrong one', async () => {
    const line = 'Ali’nin “kira” bedeli 1.500,00 € – 20 m²';
    const font = undeclared('TrueType', '/Encoding /MacRomanEncoding');
    assert.deepEqual(texts(await convert(new PdfPage().codes(72, 100, windowsCodes(line), { bytes: 1 }), { fonts: { C: font } })), [line]);
    // Letters that are what the font says stay: "María está aquí"
    const spanish = Array.from('María está aquí', char => ({ 'í': 0x92, 'á': 0x87 })[char] || char.charCodeAt(0));
    const right = await convert(new PdfPage().codes(72, 100, spanish, { bytes: 1 }), { fonts: { C: font } });
    assert.deepEqual(texts(right), ['María está aquí']);
    assert.ok(!right.codes.includes('pdfTurkishLetters'));
});

test('a title page is put right by what the pages after it show of the code page', async () => {
    const bytes = { 'ğ': 0xDB, 'İ': 0xDC, 'ı': 0xDD, 'Ş': 0xDE, 'ş': 0xDF, 'ü': 0x9F, 'Ö': 0x85, 'ö': 0x9A, 'ç': 0x8D };
    const codes = text => Array.from(text, char => bytes[char] || char.charCodeAt(0));
    const font = '<< /Type /Font /Subtype /Type1 /BaseFont /Times-Roman /Encoding /MacRomanEncoding >>';
    const pages = ['KİRA SÖZLEŞMESİ', 'Şirketin yükümlülüğü davacı tarafından yerine getirilmemiş'].map(text => new PdfPage().codes(72, 100, codes(text), { bytes: 1 }));
    const result = await convert(pages, { fonts: { C: font } });
    assert.deepEqual(texts(result), ['KİRA SÖZLEŞMESİ', '<pageBreak>', 'Şirketin yükümlülüğü davacı tarafından yerine getirilmemiş']);
});

test('letters whose number in the font\'s map lost its first half are put right, digits and signs stay', async () => {
    const cut = { 'ı': '1', 'İ': '1', 'ş': '_', 'Ş': '_', 'ğ': '\x1F', 'Ğ': '\x1F' };
    const shifted = { 'ı': '2', 'İ': '1', 'ş': '`', 'Ş': '_', 'ğ': '\x1F', 'Ğ': '\x1F' };
    const lines = ['Davalı şirket vekili, 14.03.2021 tarihli dilekçesinde davacı alacaklı olmadığını belirtti.', 'Tanık İsmail Şahin ile Işık Ltd. Şti. dinlenmiş, 21 adet imzası alınmıştır.',
        'KARŞILIĞI İNŞAAT', 'A.Ş. ve 34ABC12 plakalı araç'];
    for (const damage of [cut, shifted]) {
        const map = Object.fromEntries(Object.entries(mapOf(lines.join(''))).map(([code, char]) => [code, damage[char] || char]));
        const { font, objects } = compositeFont(map, { widths: narrowSpace });
        // The first page has only the heading, which tells little by itself
        const pages = [new PdfPage().codes(72, 100, numbersOf(lines[2])), lines.reduce((page, line, i) => page.codes(72, 100 + i * 60, numbersOf(line)), new PdfPage())];
        const result = await convert(pages, { fonts: { C: font }, objects });
        assert.deepEqual(texts(result), [lines[2], '<pageBreak>', ...lines]);
        assert.ok(result.codes.includes('pdfTurkishLetters'));
    }
});

test('real digits and signs inside words stay as they are', async () => {
    // Two glyphs for one digit, as proportional and tabular figures are, a serial number and a gap to fill in
    const lines = ['Daire 1 ve 12 m1 alan, A1 blok, AB1C plaka, ornek_1@ornek.example', 'Adı ____ ve kararı1 dosya_adı_son'];
    const codes = numbersOf(lines[0]);
    const other = 0x400;
    codes[lines[0].indexOf('B1C') + 1] = other;
    const { font, objects } = compositeFont({ ...mapOf(lines.join('')), [other]: '1' }, { widths: narrowSpace });
    const result = await convert(new PdfPage().codes(72, 100, codes).codes(72, 160, numbersOf(lines[1])), { fonts: { C: font }, objects });
    assert.deepEqual(texts(result), lines);
    assert.ok(!result.codes.includes('pdfTurkishLetters'));
});

test('spaces of a font that has several, or wide ones, aren\'t taken for a damaged ğ', async () => {
    const line = 'Davalı taraf belirtti ilgili belgeyi, dedi ile aldı ise geldi ilgi';
    const other = 0x500;
    let spaces = 0;
    const codes = numbersOf(line).map((code, i) => (line[i] === ' ' && spaces++ % 2 ? other : code));
    for (const widths of [{ ...narrowSpace, [other]: 500 }, { [other]: 500 }]) {
        const { font, objects } = compositeFont({ ...mapOf(line), [other]: ' ' }, { widths });
        const result = await convert(new PdfPage().codes(72, 100, codes), { fonts: { C: font }, objects });
        assert.deepEqual(texts(result), [line]);
    }
});

test('what a later page tells of a font isn\'t taken for another font of the same name', async () => {
    // Two documents put together: each numbers its letters itself, under LibreOffice's one name
    const damage = { 'ı': '1', 'ş': '_' };
    const line = 'Davalı şirket gelmiştir, davacı olmuştur, imza alınmıştır 1';
    const letters = [...new Set(`ış1${line}`)];
    const own = Array.from('1_Bu kiradetox');
    const codesOf = (alphabet, text) => Array.from(text, char => 0x200 + alphabet.indexOf(char));
    const fontOf = (alphabet, id) => {
        const map = Object.fromEntries(alphabet.map((char, i) => [0x200 + i, alphabet === letters ? damage[char] || char : char]));
        const { font, objects } = compositeFont(map, { name: 'Ornek', widths: { [0x200 + alphabet.indexOf(' ')]: 250 } });
        return { font: font.replace('@OrnekMap', `@${id}`), objects: { [id]: objects.OrnekMap } };
    };
    const [a, b] = [fontOf(own, 'first'), fontOf(letters, 'second')];
    const body = Array.from({ length: 14 }).reduce((page, _, i) => page.codes(72, 100 + i * 40, codesOf(letters, line), { font: 'D' }), new PdfPage());
    const pages = [new PdfPage().codes(72, 100, codesOf(own, 'Bu kira 1 adet kira1 dox_ox')), new PdfPage().codes(72, 100, codesOf(letters, 'alınır'.replace('n', 'm')), { font: 'D' }), body];
    const result = texts(await convert(pages, { fonts: { C: a.font, D: b.font }, objects: { ...a.objects, ...b.objects } }));
    assert.equal(result[0], 'Bu kira 1 adet kira1 dox_ox');
    assert.equal(result[2], 'alımır');
    assert.ok(result.join(' ').includes('Davalı şirket gelmiştir, davacı olmuştur, imza alınmıştır 1'));
});

test('a font\'s map with a range that never ends is read in no time', async () => {
    const { font, objects } = compositeFont({ 5: 'a' });
    objects.OrnekMap.data = objects.OrnekMap.data.replace('endcmap', '1 beginbfrange <00000000> <FFFFFFFF> <> endbfrange endcmap');
    const start = Date.now();
    assert.deepEqual(texts(await convert(new PdfPage().codes(72, 100, [5, 5, 5]), { fonts: { C: font }, objects })), ['aaa']);
    assert.ok(Date.now() - start < 5000);
});

test('letters the file gives no width stay together as words', async () => {
    const fonts = { N: '<< /Type /Font /Subtype /TrueType /BaseFont /Arial /FirstChar 32 /LastChar 32 /Widths [278] /Encoding /WinAnsiEncoding >>' };
    const widths = { K: 667, r: 333, i: 222, l: 222, t: 278, m: 833, s: 500, ' ': 278, '.': 278 };
    const page = new PdfPage();
    page.paragraph(260, SENTENCE);
    const line = 'Kiralanan depo teslim edildi.';
    let x = 72;
    for (const letter of line) {
        page.codes(x, 200, [letter.charCodeAt(0)], { font: 'N', bytes: 1 });
        x += (widths[letter] || 556) * 0.012;
    }
    const result = await convert(page, { fonts });
    assert.ok(result.content.includes(line), result.content);
});

test('the letters of TeX\'s own code page are put right in fonts of dots, units and section signs stay', async () => {
    // Each code a letter of the font, which names none of them
    const codes = [...Array.from({ length: 95 }, (_, i) => 32 + i), 0x19, 0x9D, 0x93, 0xA7, 0xB3, 0xE7, 0xF6, 0xFC];
    const font = `<< /Type /Font /Subtype /Type3 /FontBBox [0 0 10 10] /FontMatrix [0.1 0 0 0.1 0 0] /FirstChar 0 /LastChar 255 /Widths [${Array(256).fill(5).join(' ')}] ` +
        `/Encoding << /Type /Encoding /Differences [${codes.map(code => `${code} /a${code}`).join(' ')}] >> /CharProcs << ${codes.map(code => `/a${code} @glyph`).join(' ')} >> /Resources << >> >>`;
    const objects = { glyph: { dictionary: '', data: '5 0 0 0 4 7 d1 1 w 1 0 m 3 6 l S' } };
    const cork = { ı: 0x19, İ: 0x9D, Ş: 0x93, ğ: 0xA7, ş: 0xB3 };
    const write = (page, y, text, own = cork) => page.codes(72, y, Array.from(text, letter => own[letter] || letter.charCodeAt(0)), { font: 'T', bytes: 1 });
    const page = new PdfPage();
    write(page, 100, 'Davacı şirket ile yapılmış sözleşme için İzmir mahkemesine başvuru');
    // The next page has no word to go by
    const next = new PdfPage();
    write(next, 100, 'Bilirkişi Şükrü Dağdelen');
    next.codes(62, 100, [0x88], { font: 'S', bytes: 1 }); // A font of signs
    const signs = font.replace(/a157\b/g, 'a136').replace('157 /a136', '136 /a136');
    const result = await convert([page, next], { fonts: { T: font, S: signs }, objects });
    assert.deepEqual(texts(result).filter(text => text !== '<pageBreak>'), ['Davacı şirket ile yapılmış sözleşme için İzmir mahkemesine başvuru', '• Bilirkişi Şükrü Dağdelen']);
    assert.ok(examples(result, 'pdfTurkishLetters').includes('³ → ş'));
    // One whose codes are Latin-1's
    const latin = new PdfPage();
    write(latin, 100, 'Depo 40 m³ye kadar §5 ve §7 uygundur', {});
    const right = await convert(latin, { fonts: { T: font }, objects });
    assert.ok(right.content.includes('m³ye') && right.content.includes('§5'), right.content);
});

test('TeX\'s code page is used only for LaTeX\'s own fonts and those that show it themselves', () => {
    const { PdfParser } = loadConverter();
    const parser = new PdfParser({ loadLibrary: null, renderRegion: null });
    const cork = { ş: 0xB3, ğ: 0xA7 };
    const write = (font, y, text, own = {}) => Array.from(text, (letter, i) => {
        const code = own[letter] || letter.charCodeAt(0);
        font.codes.set(code, { raw: true });
        return { text: String.fromCharCode(code), code, font, unread: false, x0: 72 + i * 6, x1: 78 + i * 6, y, size: 12, spaced: 0 };
    });
    const makeFont = (id, more) => ({ id, codes: new Map(), ...more });
    const dots = makeFont('dots', { isType3: true });
    const texts = [
        write(dots, 100, 'şirket ile yapılmış değil sözleşme', cork),
        // Documents bound together with it: one in a font as Word embeds it, one in a font of TeX's
        write(makeFont('word', { embedded: true }), 130, 'Depo 25°C ve «temiz»'),
        write(makeFont('tex', { embedded: true }), 160, 'sözleşme taşınmaz ağır', cork)
    ];
    parser.fixTexLetters([{ chars: texts.flat() }]);
    assert.deepEqual(texts.map(chars => chars.map(({ text }) => text).join('')), ['şirket ile yapılmış değil sözleşme', 'Depo 25°C ve «temiz»', 'sözleşme taşınmaz ağır']);
});

test('the marks LibreOffice writes with OpenSymbol are told by their width, for the font it stands in for', async () => {
    // A tick and boxes of Wingdings, a ticked box of Wingdings 2, signs of Symbol
    const marks = [[0xFC, 828, '✓'], [0xFE, 925, '☑'], [0x52, 925, '☑'], [0x61, 630, 'α'], [0xB3, 794, '≥'], [0xB7, 411, '•']];
    const map = Object.fromEntries(marks.map(([code], i) => [300 + i, String.fromCharCode(0xF000 + code)]));
    const widths = Object.fromEntries(marks.map(([, width], i) => [300 + i, width]));
    const page = new PdfPage();
    marks.forEach(([, , text], i) => page.codes(72, 100 + i * 30, [300 + i]).text(100, 100 + i * 30, `Seçenek ${i}`));
    const write = async (name, more = {}) => {
        const { font, objects } = compositeFont(map, { widths: { ...widths, ...more }, name });
        return convert(page, { fonts: { C: font }, objects });
    };
    const result = await write('OpenSymbol');
    marks.forEach(([, , mark], i) => assert.ok(texts(result).some(text => text.replace(/[→ ]/g, '') === `${mark}Seçenek${i}`), `${mark}: ${texts(result).join('|')}`));
    assert.ok(!result.codes.includes('pdfSymbols'));
    // A wrong mark is worse than none: one of another width, and a font of icons
    const other = await write('OpenSymbol', { 301: 333 });
    assert.ok(!texts(other).join('').includes('☑Seçenek1') && examples(other, 'pdfSymbols').some(text => text.includes('Seçenek 1')));
    assert.ok((await write('Simgeler')).codes.includes('pdfSymbols'));
});

test('a font of drawn letters Ghostscript wrote at ten times its scale has the size it shows', async () => {
    const glyph = (scale, em) => ({
        fonts: { C: `<< /Type /Font /Subtype /Type3 /FontBBox [0 0 ${em} ${em}] /FontMatrix [${scale} 0 0 ${scale} 0 0] /FirstChar 97 /LastChar 122 /Widths [${Array(26).fill(em / 2).join(' ')}] ` +
            `/Encoding << /Differences [97 ${Array.from('abcdefghijklmnopqrstuvwxyz', letter => `/${letter}`).join(' ')}] >> /CharProcs << ${Array.from('abcdefghijklmnopqrstuvwxyz', letter => `/${letter} @glyph`).join(' ')} >> /Resources << >> >>` },
        objects: { glyph: { dictionary: '', data: `${em / 2} 0 0 0 ${em / 2} ${em} d1 0 0 ${em / 3} ${em / 2} re f` } }
    });
    const page = size => new PdfPage().codes(72, 100, Array.from('dilekce', letter => letter.charCodeAt(0)), { bytes: 1, size });
    for (const [scale, em, size] of [[1 / 2048, 2048, 12], [0.00488281, 2048, 1.2], [0.001, 1000, 12]]) {
        const { parsed } = await convert(page(size), glyph(scale, em));
        const run = parsed.elements.flatMap(({ runs }) => runs || []).find(({ text }) => text === 'dilekce');
        assert.ok(run, String(scale));
        assert.ok(Math.abs(run.fontSize - 12) <= 1, `${scale}: ${run.fontSize}`);
    }
});

test('a sliver of the next page\'s letters at a page\'s foot isn\'t text, in a font of drawn letters either', async () => {
    const letters = Array.from('abcdefghijklmnopqrstuvwxyz');
    const fonts = { C: `<< /Type /Font /Subtype /Type3 /FontBBox [0 0 2048 2048] /FontMatrix [${1 / 2048} 0 0 ${1 / 2048} 0 0] /FirstChar 97 /LastChar 122 /Widths [${Array(26).fill(1024).join(' ')}] ` +
        `/Encoding << /Differences [97 ${letters.map(letter => `/${letter}`).join(' ')}] >> /CharProcs << ${letters.map(letter => `/${letter} @glyph`).join(' ')} >> /Resources << >> >>` };
    const objects = { glyph: { dictionary: '', data: '1024 0 0 0 1024 2048 d1 0 0 700 1400 re f' } };
    const page = baseline => new PdfPage().text(72, 100, 'Sayfanın tek satırı').raw(`q 0 ${841.89 - 700} 595 600 re W n`)
        .codes(72, baseline, Array.from('baslik', letter => letter.charCodeAt(0)), { bytes: 1, size: 24 }).raw('Q');
    assert.ok(!texts(await convert(page(716), { fonts, objects })).join().includes('baslik'));
    assert.ok(texts(await convert(page(702), { fonts, objects })).join().includes('baslik'));
});

/** The letters by code of a font whose glyphs from 0xF6 on are `letters`, and the codes of a text in it */
function mapWithRun(text, letters, named) {
    const run = Object.fromEntries(Array.from(letters, (char, i) => [char, 0xF6 + i]));
    const codeOf = char => run[char] || numberOf(char);
    const map = Object.fromEntries(Array.from(text, char => [codeOf(char), run[char] ? Array.from(named)[run[char] - 0xF6] : char]));
    return { map, codes: Array.from(text, codeOf) };
}

/** A TrueType file with only a table that says which letters the glyphs from 0xF6 on are */
function fontWithLetters(letters) {
    const bytes = (value, count) => Array.from({ length: count }, (_, i) => String.fromCharCode(value / 256 ** (count - 1 - i) & 255)).join('');
    const groups = Array.from(letters, (char, i) => bytes(char.codePointAt(0), 4) + bytes(char.codePointAt(0), 4) + bytes(0xF6 + i, 4));
    const table = bytes(0, 2) + bytes(1, 2) + bytes(3, 2) + bytes(1, 2) + bytes(12, 4) +
        bytes(12, 2) + bytes(0, 2) + bytes(16 + groups.length * 12, 4) + bytes(0, 4) + bytes(groups.length, 4) + groups.join('');
    return bytes(0x00010000, 4) + bytes(1, 2) + bytes(0, 6) + 'cmap' + bytes(0, 4) + bytes(28, 4) + bytes(table.length, 4) + table;
}

test('Turkish letters that Word names by their glyphs\' order get their own names', async () => {
    const write = async (text, letters, named, file = null) => {
        const { map, codes } = mapWithRun(text, letters, named);
        const { font, objects } = compositeFont(map, { widths: narrowSpace });
        const fonts = { C: file ? font.replace('/StemV 80', '/StemV 80 /FontFile2 @file') : font };
        return convert(new PdfPage().codes(72, 100, codes), { fonts, objects: file ? { ...objects, file: { dictionary: '', data: file } } : objects });
    };
    const text = 'DAĞ İŞ YERİ değişik eşya';
    // By the run alone, and by the embedded font's own table
    for (const file of [null, fontWithLetters('ĞğİŞş')]) {
        const result = await write(text, 'ĞğİŞş', 'ĞğĠġĢ', file);
        assert.deepEqual(texts(result), [text]);
        assert.deepEqual([...new Set(examples(result, 'pdfTurkishLetters'))].sort(), ['Ġ → İ', 'ġ → Ş', 'Ģ → ş'].sort());
    }
    assert.deepEqual(texts(await write('İŞ taşı yarı', '  İŞş', '  İıĲ')), ['İŞ taşı yarı']);
    // Letters of another language, a font that has the Turkish ones too, and one that says they are right
    for (const [other, letters, file] of [['Ġurnata ta ġimgħa', '  Ġġ', null], ['DAĞ değ Ġġ İş', 'ĞğĠġ', null], ['DAĞ değ Ġġ', 'ĞğĠġ', fontWithLetters('ĞğĠġ')]]) {
        const result = await write(other, letters, letters, file);
        assert.deepEqual(texts(result), [other]);
        assert.ok(!result.codes.includes('pdfTurkishLetters'));
    }
});

test('the Ş of a heading in a font without other such letters isn\'t written as ı', async () => {
    const write = async (text, letters, named, file = null) => {
        const { map, codes } = mapWithRun(text, letters, named);
        const { font, objects } = compositeFont(map, { widths: narrowSpace });
        const fonts = { C: file ? font.replace('/StemV 80', '/StemV 80 /FontFile2 @file') : font };
        return texts(await convert(new PdfPage().codes(72, 100, codes), { fonts, objects: file ? { ...objects, file: { dictionary: '', data: file } } : objects }));
    };
    const heading = 'İŞ SÖZLEŞMESİ';
    assert.deepEqual(await write(heading, '  İŞ', '  İı', fontWithLetters('ĞğİŞş')), [heading]);
    // Without the font's table, among capitals only, or where the next one is no Turkish letter
    assert.deepEqual(await write(heading, '  İŞ', '  İı'), [heading]);
    assert.deepEqual(await write('İŞ YERİ eşya', '  İŞş', '  İıĲ'), ['İŞ YERİ eşya']);
    for (const text of ['İlk yarı', 'İLK yarı', 'İl ı bendi']) assert.deepEqual(await write(text, '  İı', '  İı'), [text]);
});

test('a font embedded in part twice has its own name, without either tag', async () => {
    const familyOf = async name => {
        const { font, objects } = compositeFont(mapOf(REPLY), { widths: narrowSpace });
        const result = await convert(new PdfPage().codes(72, 100, numbersOf(REPLY)), { fonts: { C: font.replaceAll('/Ornek ', `/${name} `) }, objects });
        const run = runWith(result, 'Davalı');
        return [run.fontFamily, Boolean(run.bold)];
    };
    for (const tag of ['ABCDEF+', 'ABCDEF+BCDEEE+', 'ABCDEF+BCDEEE#E5#BC#AB']) {
        assert.deepEqual(await familyOf(`${tag}TimesNewRomanPSMT`), ['Times New Roman', false], tag);
        assert.deepEqual(await familyOf(`${tag}Arial-BoldMT`), ['Arial', true], tag);
    }
    // Capitals without a plus sign are a name
    assert.equal((await familyOf('ORNEKX'))[0], 'ORNEKX');
});

test('a font named "BdIta" is bold and italic', async () => {
    const page = new PdfPage().text(72, 100, 'Sonuç ve istem', { font: 'S' }).text(72, 130, 'Davanın kabulüne karar verilmesini dileriz.');
    const { parsed } = await convert(page, { fonts: { S: undeclared('Type1', '/Encoding /WinAnsiEncoding').replaceAll('TimesNewRomanPSMT', 'C059-BdIta') } });
    const run = parsed.elements.flatMap(({ runs = [] }) => runs).find(({ text }) => /Sonu/.test(text || ''));
    assert.ok(run && run.bold && run.italic, JSON.stringify(run));
});
