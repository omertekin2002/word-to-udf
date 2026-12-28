const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries, loadConverter } = require('./helpers');
const { petitions } = require('./fixtures/petitions');

// List markers. A bullet level is written as the documented BulletType that draws its bullet
// character (Docs.md, "Madde İşareti Türleri"), read through the level's symbol font as w:sym is;
// a numbered level as the NumberType that draws its marker. A marker the UDF has no form for (another
// bullet, number text around or beyond the level's own number, another number format, a start other
// than 1) is written as text (see list-numbers-text.test.js). Only one that can't be written either way (a
// picture bullet, a symbol with no character, an unknown number format) is a listMarkers note.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const numPr = (numId, ilvl = 0) => `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`;
const item = (text, numId, ilvl = 0) => p(r(text), numPr(numId, ilvl));

/** A w:lvl; font goes in its w:rPr/w:rFonts, as Word writes a bullet level's font */
const lvl = (ilvl, numFmt, lvlText, { start = 1, font = '', extra = '' } = {}) =>
    `<w:lvl w:ilvl="${ilvl}">${start === null ? '' : `<w:start w:val="${start}"/>`}<w:numFmt w:val="${numFmt}"/>` +
    `<w:lvlText w:val="${lvlText}"/>${extra}<w:lvlJc w:val="left"/>` +
    (font ? `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:hint="default"/></w:rPr>` : '') + '</w:lvl>';
const abstractNum = (id, levels) => `<w:abstractNum w:abstractNumId="${id}">${levels}</w:abstractNum>`;
const num = (numId, abstractNumId, overrides = '') =>
    `<w:num w:numId="${numId}"><w:abstractNumId w:val="${abstractNumId}"/>${overrides}</w:num>`;
/** One list per level definition: list i + 1 uses abstractNum i, whose level ilvl is the given one */
const lists = levels => levels.map(([ilvl, ...args], i) => abstractNum(i, lvl(ilvl, ...args))).join('') +
    levels.map((_, i) => num(i + 1, i)).join('');

// The parser runs in its own realm; copy its values into this one so deepEqual can compare them
const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);
const occurrences = (parsed, code) => (finding(parsed, code) || { occurrences: [] }).occurrences;

/** The <paragraph> holding this text */
const paragraphOf = (doc, content, text) => {
    const el = [...doc.querySelectorAll('content')].find(c => textOf(c, content) === text);
    assert.ok(el, `content ${text}`);
    return el.closest('paragraph');
};

const DOCUMENTED_BULLET_TYPES = ['BULLET_TYPE_ELLIPSE', 'BULLET_TYPE_RECTANGLE', 'BULLET_TYPE_ARROW', 'BULLET_TYPE_DIAMOND',
    'BULLET_TYPE_DIAMOND_2', 'BULLET_TYPE_TRIANGLE', 'BULLET_TYPE_RECTANGLE_D'];

test('the issue\'s reproduction: bullets map to the documented BulletType, and markers the UDF has no form for are written as text', async () => {
    const cases = [
        ['Kare', [0, 'bullet', '', { font: 'Wingdings' }], 'BulletType', 'BULLET_TYPE_RECTANGLE', false],
        ['Tire', [0, 'bullet', '-'], 'BulletType', null, true],
        ['Madde', [0, 'decimal', 'MADDE %1:'], 'NumberType', null, true],
        ['Parantez', [0, 'decimal', '(%1)'], 'NumberType', null, true],
        ['Dörtten', [0, 'decimal', '%1.', { start: 4 }], 'NumberType', null, true],
        ['Birinci', [0, 'ordinalText', '%1'], 'NumberType', null, true]
    ];
    const { doc, content, parsed } = await convertBody(cases.map(([text], i) => item(text, i + 1)).join(''),
        { numbering: lists(cases.map(([, level]) => level)) });

    for (const [text, , attribute, value] of cases) {
        assert.equal(paragraphOf(doc, content, text).getAttribute(attribute), value, text);
    }
    assert.equal(content, 'Kare-\tTireMADDE 1:\tMadde(1)\tParantez4.\tDörttenBirinci\tBirinci');
    assert.deepEqual(findingSummaries(parsed.findings),
        [{ code: 'listNumbersAsText', count: 5, examples: ['- Tire', 'MADDE 1: Madde', '(1) Parantez'] }]);
    assert.deepEqual(occurrences(parsed, 'listNumbersAsText')[0], { example: '- Tire', location: { kind: 'paragraph', paragraph: 2 } });
});

test('bullet characters, read through their symbol font, map to the documented BulletType without a note', async () => {
    const cases = [
        ['Wingdings F0A7', ['', 'Wingdings'], 'BULLET_TYPE_RECTANGLE'],
        ['Wingdings 00A7', ['§', 'Wingdings'], 'BULLET_TYPE_RECTANGLE'],
        ['Symbol F0B7', ['', 'Symbol'], 'BULLET_TYPE_ELLIPSE'],
        ['Symbol 00B7', ['·', 'Symbol'], 'BULLET_TYPE_ELLIPSE'],
        ['plain bullet', ['•', ''], 'BULLET_TYPE_ELLIPSE'],
        ['black circle', ['●', 'Arial'], 'BULLET_TYPE_ELLIPSE'],
        ['black square', ['■', ''], 'BULLET_TYPE_RECTANGLE'],
        ['diamond', ['◆', ''], 'BULLET_TYPE_DIAMOND'],
        ['Wingdings v', ['v', 'Wingdings'], 'BULLET_TYPE_DIAMOND'],
        ['lozenge', ['◊', ''], 'BULLET_TYPE_DIAMOND_2'],
        ['triangle', ['▲', ''], 'BULLET_TYPE_TRIANGLE'],
        ['white square', ['□', ''], 'BULLET_TYPE_RECTANGLE_D'],
        ['Wingdings q', ['q', 'Wingdings'], 'BULLET_TYPE_RECTANGLE_D'],
        ['Wingdings F0D8', ['', 'Wingdings'], 'BULLET_TYPE_ARROW'],
        ['arrowhead', ['➤', ''], 'BULLET_TYPE_ARROW'],
        ['pointer', ['►', ''], 'BULLET_TYPE_ARROW']
    ];
    const { doc, content, parsed } = await convertBody(cases.map(([text], i) => item(text, i + 1)).join(''),
        { numbering: lists(cases.map(([, [lvlText, font]]) => [0, 'bullet', lvlText, { font }])) });

    for (const [text, , type] of cases) {
        const para = paragraphOf(doc, content, text);
        assert.equal(para.getAttribute('Bulleted'), 'true', text);
        assert.equal(para.getAttribute('BulletType'), type, text);
        assert.equal(para.getAttribute('Numbered'), null, text);
    }
    assert.equal(finding(parsed, 'listMarkers'), undefined);
});

test('a level\'s font is read from w:ascii, else w:hAnsi', async () => {
    const level = font => `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val=""/>` +
        `<w:rPr><w:rFonts ${font}/></w:rPr></w:lvl>`;
    const { doc, content, parsed } = await convertBody(item('hAnsi', 1) + item('ascii', 2), {
        numbering: abstractNum(0, level('w:hAnsi="Wingdings"')) + abstractNum(1, level('w:ascii="Wingdings" w:hAnsi="Symbol"')) +
            num(1, 0) + num(2, 1)
    });
    assert.equal(paragraphOf(doc, content, 'hAnsi').getAttribute('BulletType'), 'BULLET_TYPE_RECTANGLE');
    assert.equal(paragraphOf(doc, content, 'ascii').getAttribute('BulletType'), 'BULLET_TYPE_RECTANGLE');
    assert.equal(finding(parsed, 'listMarkers'), undefined);
});

test('a picture bullet, and a symbol with no known character, are written as ELLIPSE and reported once per paragraph', async () => {
    const cases = [
        ['Resim', ['', 'Symbol', '<w:lvlPicBulletId w:val="0"/>']],
        ['Bilinmeyen', ['\uF0FF', 'Wingdings']]
    ];
    // Two paragraphs in each list: each is counted
    const { doc, content, parsed } = await convertBody(
        cases.map(([text], i) => item(text, i + 1) + item(`${text} 2`, i + 1)).join(''),
        { numbering: lists(cases.map(([, [lvlText, font, extra = '']]) => [0, 'bullet', lvlText, { font, extra }])) });

    for (const [text] of cases) {
        for (const each of [text, `${text} 2`]) {
            assert.equal(paragraphOf(doc, content, each).getAttribute('BulletType'), 'BULLET_TYPE_ELLIPSE', each);
        }
    }
    const found = finding(parsed, 'listMarkers');
    assert.equal(found.count, cases.length * 2);
    assert.deepEqual(found.examples, ['Resim', 'Resim 2', 'Bilinmeyen']);
});

test('a Wingdings bullet no BulletType draws is written as its Unicode character', async () => {
    const { content, parsed } = await convertBody(item('Telefon', 1), { numbering: lists([[0, 'bullet', '\uF028', { font: 'Wingdings' }]]) });
    assert.equal(content, '☎\tTelefon');
    assert.deepEqual(findingSummaries(parsed.findings).map(({ code }) => code), ['listNumbersAsText']);
});

test('the hollow ring LibreOffice saves as a Wingdings 2 bullet is written as a ring', async () => {
    const { content } = await convertBody(item('Alt madde', 1), { numbering: lists([[0, 'bullet', '\uF081', { font: 'Wingdings 2' }]]) });
    assert.equal(content, '○\tAlt madde');
});

test('a numbered level gets the NumberType that draws its marker; any other marker is written as text', async () => {
    const cases = [
        // [text, level, NumberType or marker text]
        ['Madde', [0, 'decimal', 'MADDE %1:'], 'MADDE 1:'],
        ['Parantez', [0, 'decimal', '(%1)'], '(1)'],
        ['Çok düzey', [1, 'decimal', '%1.%2.'], '1.1.'],
        ['Sıfırlı', [0, 'decimalZero', '%1.'], '01.'],
        ['Yalın', [0, 'decimal', '%1'], '1'],
        ['Paragraf işareti', [0, 'decimal', '§ %1'], '§ 1'],
        ['Harf tire', [0, 'lowerLetter', '%1-'], 'a-'],
        ['Nokta', [0, 'decimal', '%1.'], 'NUMBER_TYPE_NUMBER_DOT', false],
        ['Kapanış', [0, 'decimal', '%1)'], 'NUMBER_TYPE_NUMBER_PARENTHESIS', false],
        ['Tire', [0, 'decimal', '%1-'], 'NUMBER_TYPE_NUMBER_TRE', false],
        ['Harf', [0, 'lowerLetter', '%1)'], 'NUMBER_TYPE_CHAR_SMALL_PARENTHESIS', false],
        ['Romen', [0, 'upperRoman', '%1.'], 'NUMBER_TYPE_ROMAN_BIG_DOT', false],
        ['İkinci düzey', [1, 'lowerLetter', '%2)'], 'NUMBER_TYPE_CHAR_SMALL_PARENTHESIS', false]
    ];
    const { doc, content, parsed } = await convertBody(
        cases.map(([text, [ilvl]], i) => item(text, i + 1, ilvl)).join(''),
        { numbering: lists(cases.map(([, level]) => level)) });

    for (const [text, [ilvl], type] of cases) {
        const para = paragraphOf(doc, content, text);
        const drawn = type.startsWith('NUMBER_TYPE_');
        assert.equal(para.getAttribute('Numbered'), drawn ? 'true' : null, text);
        assert.equal(para.getAttribute('NumberType'), drawn ? type : null, text);
        assert.equal(para.getAttribute('ListLevel'), drawn ? String(ilvl) : null, text);
        if (!drawn) assert.ok(content.includes(`${type}\t${text}`), text);
    }
    assert.equal(finding(parsed, 'listMarkers'), undefined);
    assert.equal(finding(parsed, 'listNumbersAsText').count, cases.filter(([, , type]) => !type.startsWith('NUMBER_TYPE_')).length);
});

test('a start value other than 1 is written as text: w:start, or the paragraph\'s list\'s w:startOverride for that level', async () => {
    const { doc, content, parsed } = await convertBody(
        item('Dörtten', 1) + item('Yeniden bir', 2) + item('Üçten', 3) + item('Düz', 4) + item('Sıfırdan', 5) + item('Belirsiz', 6), {
            numbering: abstractNum(0, lvl(0, 'decimal', '%1.', { start: 4 })) +
                abstractNum(1, lvl(0, 'decimal', '%1.')) + abstractNum(2, lvl(0, 'decimal', '%1.', { start: 0 })) +
                abstractNum(3, lvl(0, 'decimal', '%1.', { start: null })) +
                // Word's Restart at 1 on a list whose level starts at 4
                num(1, 0) + num(2, 0, '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>') +
                // Set Numbering Value to 3 on a level that starts at 1
                num(3, 1, '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="3"/></w:lvlOverride>') +
                num(4, 1) + num(5, 2) + num(6, 3)
        });

    // Düz's list shares Üçten's abstract numbering, so it continues Üçten's count (LibreOffice: 3. 4.).
    // A level without w:start starts at 0 (ECMA-376 Part 1, 17.9.25), as LibreOffice draws it.
    assert.equal(content, '4.\tDörttenYeniden bir3.\tÜçten4.\tDüz0.\tSıfırdan0.\tBelirsiz');
    assert.equal(paragraphOf(doc, content, 'Yeniden bir').getAttribute('NumberType'), 'NUMBER_TYPE_NUMBER_DOT');
    assert.equal(finding(parsed, 'listMarkers'), undefined);
    assert.equal(finding(parsed, 'listNumbersAsText').count, 5);
});

test('a start override on a level the list doesn\'t define makes no definition, and a level override\'s own w:start is ignored', async () => {
    const { doc, content, parsed } = await convertBody(item('Tanımsız', 1, 1) + item('Geçersiz kılınan', 2), {
        numbering: abstractNum(0, lvl(0, 'decimal', '%1.')) +
            num(1, 0, '<w:lvlOverride w:ilvl="1"><w:startOverride w:val="5"/></w:lvlOverride>') +
            num(2, 0, `<w:lvlOverride w:ilvl="0">${lvl(0, 'decimal', '%1.', { start: 7 })}</w:lvlOverride>`)
    });
    // Level 1 of list 1 has no definition: numbered 1. and reported
    assert.equal(paragraphOf(doc, content, 'Tanımsız').getAttribute('NumberType'), 'NUMBER_TYPE_NUMBER_DOT');
    assert.deepEqual(occurrences(parsed, 'listMarkers').map(o => o.example), ['Tanımsız']);
    // Word ignores w:start in a level override (MS-OI29500, 17.9.25)
    assert.equal(paragraphOf(doc, content, 'Geçersiz kılınan').getAttribute('NumberType'), 'NUMBER_TYPE_NUMBER_DOT');
    assert.equal(finding(parsed, 'listNumbersAsText'), undefined);
});

test('a list missing from numbering.xml (written unnumbered) and a level without a number (numFmt none) give no note', async () => {
    for (const options of [{}, { numbering: abstractNum(0, lvl(0, 'none', '')) + num(1, 0) }]) {
        const { parsed } = await convertBody(item('Bir', 1) + item('İki', 2), options);
        assert.equal(finding(parsed, 'listMarkers'), undefined, JSON.stringify(options));
    }
});

test('list markers written as text are reported and located in a table cell, a text box, and the header and footer', async () => {
    const tbl = cells => '<w:tbl><w:tblGrid>' + cells.map(() => '<w:gridCol w:w="4000"/>').join('') + '</w:tblGrid>' +
        `<w:tr>${cells.map(inner => `<w:tc>${inner}</w:tc>`).join('')}</w:tr></w:tbl>`;
    const textBox = inner => '<w:r><w:drawing><wp:anchor><wp:extent cx="914400" cy="914400"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
        `<wps:wsp><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp>` +
        '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
    const parts = [
        { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: item('Üst madde', 1) },
        { name: 'footer1.xml', root: 'ftr', type: 'footer', id: 'rIdFooter1', inner: item('Alt madde', 1) }
    ];
    const sectPr = '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:footerReference w:type="default" r:id="rIdFooter1"/>';
    const { doc, content, parsed } = await convertBody(
        tbl([p(r('A')), item('Hücre maddesi', 1)]) + p(textBox(item('Kutu maddesi', 1))) + item('Gövde maddesi', 2),
        { numbering: abstractNum(0, lvl(0, 'bullet', '-')) + abstractNum(1, lvl(0, 'bullet', '', { font: 'Wingdings' })) +
            num(1, 0) + num(2, 1), parts, sectPr });

    assert.equal(paragraphOf(doc, content, 'Hücre maddesi').getAttribute('BulletType'), null);
    assert.equal(paragraphOf(doc, content, 'Gövde maddesi').getAttribute('BulletType'), 'BULLET_TYPE_RECTANGLE');
    const found = occurrences(parsed, 'listNumbersAsText');
    assert.deepEqual(found.map(o => o.example).sort(), ['- Alt madde', '- Hücre maddesi', '- Kutu maddesi', '- Üst madde'].sort());
    assert.deepEqual(found.find(o => o.example === '- Hücre maddesi').location, { kind: 'cell', table: 1, row: 1, cell: 2 });
    assert.equal(finding(parsed, 'listNumbersAsText').count, 4);
});

test('a body list paragraph holding only a page break is written as an empty item before the break', async () => {
    const { doc, content, parsed } = await convertBody(p('<w:r><w:br w:type="page"/></w:r>', numPr(1)) + p(r('Sonra')), {
        numbering: abstractNum(0, lvl(0, 'bullet', '-')) + num(1, 0)
    });
    assert.ok(content.startsWith('-\t'));
    assert.ok(doc.querySelector('page-break'));
    assert.equal(finding(parsed, 'listNumbersAsText').count, 1);
});

test('only documented BulletType values are written', async () => {
    const characters = ['•', '■', '□', '◆', '◊', '▲', '➤', '-', 'o', '✓'];
    const { doc } = await convertBody(characters.map((c, i) => item(`Madde ${i}`, i + 1)).join(''),
        { numbering: lists(characters.map(c => [0, 'bullet', c])) });
    const written = [...doc.querySelectorAll('paragraph[BulletType]')].map(el => el.getAttribute('BulletType'));
    // The last three have no BulletType
    assert.equal(written.length, characters.length - 3);
    for (const type of written) assert.ok(DOCUMENTED_BULLET_TYPES.includes(type), type);
    assert.deepEqual(new Set(written), new Set(DOCUMENTED_BULLET_TYPES));
});

test('the petition fixtures give no list marker note', async () => {
    for (const petition of petitions) {
        const { DocxParser } = loadConverter();
        const parsed = await new DocxParser().parse(await petition.build());
        assert.ok(!plain(parsed.findings).some(f => ['listMarkers', 'listNumbersAsText'].includes(f.code)), petition.name);
    }
});
