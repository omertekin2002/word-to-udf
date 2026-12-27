const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { convertBody, textOf, findingSummaries } = require('./helpers');

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
/** A w:sym element, without its run */
const symEl = (font, char) => `<w:sym${font === null ? '' : ` w:font="${font}"`} w:char="${char}"/>`;
/** A run holding one w:sym */
const sym = (font, char, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}${symEl(font, char)}</w:r>`;
const tbl = cells => '<w:tbl><w:tblGrid>' + cells.map(() => '<w:gridCol w:w="4000"/>').join('') + '</w:tblGrid>' +
    `<w:tr>${cells.map(inner => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`).join('')}</w:tr></w:tbl>`;
const part = (kind, inner) => ({
    name: `${kind}1.xml`,
    root: kind === 'header' ? 'hdr' : 'ftr',
    type: kind,
    id: `rId${kind === 'header' ? 'Header' : 'Footer'}1`,
    inner
});
const references = '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:footerReference w:type="default" r:id="rIdFooter1"/>';

// The parser runs in its own realm; copy its values into this one so deepEqual can compare them
const plain = value => JSON.parse(JSON.stringify(value));
const findingsOf = parsed => findingSummaries(parsed.findings);

/** Text of each body paragraph (header, footer and table paragraphs excluded), from the CDATA pool */
const bodyParagraphs = (doc, content) => [...doc.querySelectorAll('elements > paragraph')]
    .map(el => [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join(''));

/** The content element holding exactly this text */
const elementWithText = (doc, content, text) => {
    const found = [...doc.querySelectorAll('elements content[startOffset]')].filter(el => textOf(el, content) === text);
    assert.equal(found.length, 1, `${JSON.stringify(text)} is held by ${found.length} elements`);
    return found[0];
};

const occurrences = (text, needle) => text.split(needle).length - 1;

test('Wingdings check boxes become ☑ and □ in place, with their run\'s formatting', async () => {
    const { doc, content, parsed } = await convertBody(p(
        r('Kabul ') + sym('Wingdings', 'F0FE', '<w:b/>') + r(' Ret ') + sym('Wingdings', 'F0A8') + r(' sağ')));

    assert.deepEqual(bodyParagraphs(doc, content), ['Kabul ☑ Ret □ sağ']);
    assert.equal(content.indexOf('☑'), 'Kabul '.length);
    assert.equal(content.indexOf('□'), 'Kabul ☑ Ret '.length);
    assert.equal(elementWithText(doc, content, '☑').getAttribute('bold'), 'true');
    assert.equal(elementWithText(doc, content, '□').getAttribute('bold'), null);
    assert.deepEqual(findingsOf(parsed), [
        { code: 'symbols', count: 2, examples: ['Wingdings F0FE → ☑', 'Wingdings F0A8 → □'] }
    ]);
});

test('a symbol between texts of one run joins that run\'s text, once', async () => {
    const run = `<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">Tebligat: </w:t>${symEl('Wingdings', 'F078')}` +
        '<w:t xml:space="preserve"> e-tebligat</w:t></w:r>';
    const { doc, content, parsed } = await convertBody(p(run));

    assert.deepEqual(plain(parsed.elements[0].runs.map(item => [item.type, item.text, item.italic])),
        [['text', 'Tebligat: ☒ e-tebligat', true]]);
    assert.equal(elementWithText(doc, content, 'Tebligat: ☒ e-tebligat').getAttribute('italic'), 'true');
    assert.equal(occurrences(content, '☒'), 1);
});

test('the plain 00xx form of w:char maps like the F0xx form, in any letter case', async () => {
    const { doc, content } = await convertBody(
        p(sym('Wingdings', 'F0FE') + sym('Wingdings', '00FE') + sym('Wingdings', 'fe') + sym('Wingdings', 'f0a8') + sym('Wingdings', '00A8')));
    assert.deepEqual(bodyParagraphs(doc, content), ['☑☑☑□□']);
});

test('font names match ignoring case and surrounding spaces', async () => {
    const { doc, content, parsed } = await convertBody(
        p(sym('WINGDINGS', 'F0FC') + sym('wingdings 2', 'F054') + sym('Wingdings 2', 'F052') + sym(' symbol ', 'F061')));
    assert.deepEqual(bodyParagraphs(doc, content), ['✓☒☑α']);
    assert.deepEqual(findingsOf(parsed)[0].examples, ['WINGDINGS F0FC → ✓', 'wingdings 2 F054 → ☒', 'Wingdings 2 F052 → ☑']);
});

test('Symbol-font Greek letters, bullets and signs map to their symbol.txt code points', async () => {
    // [w:char, the Unicode value Adobe's symbol.txt gives that code]
    const cases = [
        ['F061', 0x03B1], ['F062', 0x03B2], ['F067', 0x03B3], ['F064', 0x03B4], ['F06D', 0x03BC], ['F070', 0x03C0],
        ['F073', 0x03C3], ['F077', 0x03C9], ['F044', 0x0394], ['F053', 0x03A3], ['F057', 0x03A9], ['F050', 0x03A0],
        ['F0B7', 0x2022], ['F0A3', 0x2264], ['F0B3', 0x2265], ['F0B1', 0x00B1], ['F0B4', 0x00D7], ['F0B9', 0x2260],
        ['F0BB', 0x2248], ['F0B0', 0x00B0], ['F0AE', 0x2192], ['F0DE', 0x21D2], ['F0A0', 0x20AC], ['F02D', 0x2212],
        ['0041', 0x0391], ['F0E1', 0x2329], ['F0F1', 0x232A]
    ];
    const { doc, content } = await convertBody(p(cases.map(([char]) => sym('Symbol', char)).join('')));
    assert.deepEqual(bodyParagraphs(doc, content), [String.fromCodePoint(...cases.map(([, code]) => code))]);
});

test('every Wingdings table entry cites its glyph in L2/11-052R, and every listed UCS value matches', () => {
    const source = fs.readFileSync(path.join(__dirname, '..', 'js', 'docx-parser.js'), 'utf8');
    const tables = source.slice(source.indexOf("    'wingdings': {"), source.indexOf('\n};', source.indexOf("    'wingdings': {")));
    let font = null;
    let entries = 0;
    for (const line of tables.split('\n')) {
        const opening = line.match(/^ {4}'(wingdings(?: 2)?)': \{/);
        if (opening) {
            font = opening[1] === 'wingdings' ? '1' : '2';
            continue;
        }
        const entry = line.match(/^ {8}0x([0-9A-F]{2}): '(.)',? \/\/ w-(\d)(\d{3}) (.+)$/u);
        if (!entry) {
            assert.match(line, /^ {4}\},?$|^\s*$/, `unexpected line in the Wingdings tables: ${line}`);
            continue;
        }
        entries++;
        const [, code, text, set, glyph, comment] = entry;
        assert.equal(set, font, `${line}: the glyph ID is from the other font`);
        assert.equal(Number(glyph), parseInt(code, 16), `${line}: the glyph ID is not this code`);
        const cited = comment.match(/U\+([0-9A-F]{4,5})/);
        assert.ok(cited, `${line}: no Unicode value cited`);
        assert.equal(text.codePointAt(0), parseInt(cited[1], 16), `${line}: the character is not the cited one`);
    }
    assert.ok(entries >= 30, `only ${entries} entries were checked`);
});

test('an unmapped symbol writes nothing but is listed, and every symbol is counted', async () => {
    const { doc, content, parsed } = await convertBody(p(
        r('A') + sym('Webdings', 'F021') + r('B') + sym('Wingdings', 'F0FF') + sym('Symbol', 'F0E6') +
        sym('Wingdings', 'E0FE') + sym('Wingdings', 'XYZ') + sym('Wingdings', 'F0FE') + r('C')));

    assert.deepEqual(bodyParagraphs(doc, content), ['AB☑C']);
    const [finding] = findingsOf(parsed);
    assert.equal(finding.code, 'symbols');
    assert.equal(finding.count, 6);
    // Up to three examples: an unmapped symbol has no arrow
    assert.deepEqual(finding.examples, ['Webdings F021', 'Wingdings F0FF', 'Symbol F0E6']);
});

test('a w:sym without w:font uses the run\'s font', async () => {
    const { doc, content, parsed } = await convertBody(p(
        sym(null, 'F0FE', '<w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/>') + sym(null, 'F0FE')));
    assert.deepEqual(bodyParagraphs(doc, content), ['☑']);
    assert.deepEqual(findingsOf(parsed)[0].examples, ['Wingdings F0FE → ☑', 'Times New Roman F0FE']);
});

test('All Caps upper-cases the run\'s text but not its symbols', async () => {
    const run = `<w:r><w:rPr><w:caps/></w:rPr><w:t xml:space="preserve">açı </w:t>${symEl('Symbol', 'F061')}</w:r>`;
    const { doc, content } = await convertBody(p(run));
    assert.deepEqual(bodyParagraphs(doc, content), ['AÇI α']);
});

test('a symbol in a hidden run writes nothing and is reported as hidden text', async () => {
    const { doc, content, parsed } = await convertBody(p(r('Görünen') + sym('Wingdings', 'F0FE', '<w:vanish/>')));
    assert.deepEqual(bodyParagraphs(doc, content), ['Görünen']);
    assert.equal(content.includes('☑'), false);
    assert.deepEqual(findingsOf(parsed), [{ code: 'hiddenText', count: 1, examples: [] }]);
});

test('symbols in table cells, headers and footers convert the same way', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('Gövde')) + tbl([p(sym('Wingdings', 'F0FE') + r(' Evet')), p(sym('Wingdings', 'F0A8') + r(' Hayır'))]), {
            sectPr: references,
            parts: [
                part('header', p(r('Büro ') + sym('Wingdings', 'F0D8'))),
                // A footer that holds only a symbol is still written
                part('footer', p(sym('Symbol', 'F0A7')))
            ]
        });

    const cells = [...doc.querySelectorAll('cell paragraph')]
        .map(el => [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join(''));
    assert.deepEqual(cells, ['☑ Evet', '□ Hayır']);
    const texts = selector => [...doc.querySelectorAll(`${selector} content[startOffset]`)].map(el => textOf(el, content)).join('');
    assert.equal(texts('header'), 'Büro ➢');
    assert.equal(texts('footer'), '♣');
    assert.ok(content.startsWith('Büro ➢'));
    assert.ok(content.endsWith('♣'));
    assert.equal(findingsOf(parsed)[0].count, 4);
});

test('symbols in referenced footnotes and endnotes are written and counted per reference; unreferenced notes add nothing', async () => {
    const { content, parsed } = await convertBody(
        p(r('Dipnotlu') + '<w:r><w:footnoteReference w:id="1"/></w:r>') +
        p(r('Son notlu') + '<w:r><w:endnoteReference w:id="1"/></w:r>'), {
            footnotes: {
                1: p(sym('Wingdings', 'F0FC') + r(' onaylandı')),
                2: p(sym('Wingdings', 'F0FB') + r(' kullanılmayan'))
            },
            endnotes: { 1: p(r('Seçim ') + sym('Wingdings 2', 'F054')) }
        });

    assert.ok(content.includes('✓ onaylandı'));
    assert.ok(content.includes('Seçim ☒'));
    assert.equal(content.includes('✗'), false);
    const symbols = findingsOf(parsed).find(finding => finding.code === 'symbols');
    assert.deepEqual(symbols, { code: 'symbols', count: 2, examples: ['Wingdings F0FC → ✓', 'Wingdings 2 F054 → ☒'] });
});

test('a positional tab (w:ptab) becomes a tab', async () => {
    const run = '<w:r><w:t>Sol</w:t><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/><w:t>sağ</w:t></w:r>';
    const { content, parsed } = await convertBody(p(run));
    assert.deepEqual(plain(parsed.elements[0].runs.map(item => item.type)), ['text', 'tab', 'text']);
    assert.ok(content.startsWith('Sol\tsağ'));
});

test('a hidden run in a referenced note writes nothing, its symbols included, and is reported as hidden text', async () => {
    const styles = '<w:style w:type="character" w:styleId="Gizli"><w:name w:val="Gizli"/><w:rPr><w:vanish/></w:rPr></w:style>';
    const { content, parsed } = await convertBody(
        p(r('Dipnotlu') + '<w:r><w:footnoteReference w:id="1"/></w:r>') +
        p(r('Son notlu') + '<w:r><w:endnoteReference w:id="1"/></w:r>'), {
            styles,
            footnotes: {
                1: p(r('Seçim: ') + sym('Wingdings', 'F0FE', '<w:vanish/>') + sym('Wingdings', 'F0A8') + r(' taslak', '<w:vanish/>')),
                // Unreferenced: never written, so it reports nothing
                2: p(r('Kullanılmayan ') + sym('Wingdings', 'F0FE', '<w:vanish/>'))
            },
            endnotes: { 1: p(r('Görünen ') + r('stille gizli', '<w:rStyle w:val="Gizli"/>')) }
        });

    assert.ok(content.includes('1. Seçim: □'));
    assert.equal(content.includes('☑'), false);
    assert.equal(content.includes('taslak'), false);
    assert.equal(content.includes('stille gizli'), false);
    assert.ok(content.includes('Görünen'));
    assert.deepEqual(findingsOf(parsed).filter(finding => ['hiddenText', 'symbols'].includes(finding.code)), [
        { code: 'hiddenText', count: 2, examples: ['taslak', 'stille gizli'] },
        { code: 'symbols', count: 1, examples: ['Wingdings F0A8 → □'] }
    ]);
});

test('a w:sym without w:font in a footnote or endnote uses the run\'s font, as in the body', async () => {
    const wingdingsRun = sym(null, 'F0FE', '<w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/>');
    const { content, parsed } = await convertBody(
        p(r('Dipnotlu') + '<w:r><w:footnoteReference w:id="1"/></w:r>') +
        p(r('Son notlu') + '<w:r><w:endnoteReference w:id="1"/></w:r>'), {
            footnotes: { 1: p(wingdingsRun + r(' dipnotta')) },
            endnotes: { 1: p(wingdingsRun + r(' son notta')) }
        });

    assert.ok(content.includes('☑ dipnotta'));
    assert.ok(content.includes('☑ son notta'));
    assert.deepEqual(findingsOf(parsed).find(finding => finding.code === 'symbols'),
        { code: 'symbols', count: 2, examples: ['Wingdings F0FE → ☑'] });
});

// Text typed in a symbol font: w:t in a run whose font is Symbol, Wingdings or Wingdings 2
const wingdings = '<w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/>';
const symbolFont = '<w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/>';
// Normal in Arial, so the text font a symbol-font run falls back to is told apart from the defaults
const ARIAL_NORMAL = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>' +
    '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr></w:style>';
const families = doc => [...doc.querySelectorAll('content')].map(el => el.getAttribute('family')).filter(Boolean);
const SYMBOL_FAMILY = /^(symbol|wingdings( 2)?)$/i;

test('text typed in Wingdings is written as the characters Word shows, in the paragraph\'s text font, and reported', async () => {
    const { doc, content, parsed } = await convertBody(p(r('þ', wingdings) + r(' Kabul') + r('', wingdings) + r(' Ret')),
        { styles: ARIAL_NORMAL });

    assert.deepEqual(bodyParagraphs(doc, content), ['☑ Kabul☑ Ret']);
    assert.equal(content.includes('þ'), false);
    assert.equal(content.includes(''), false);
    for (const el of [...doc.querySelectorAll('elements content[startOffset]')].filter(el => textOf(el, content).includes('☑'))) {
        assert.equal(el.getAttribute('family'), 'Arial');
    }
    assert.deepEqual(families(doc).filter(family => SYMBOL_FAMILY.test(family)), []);
    assert.deepEqual(findingsOf(parsed), [
        { code: 'symbols', count: 2, examples: ['Wingdings FE → ☑', 'Wingdings F0FE → ☑'] }
    ]);
});

test('text typed in Symbol is written as Greek letters and signs, keeping its other formatting', async () => {
    const { doc, content, parsed } = await convertBody(p(r('Açı ') + r('a b£', `${symbolFont}<w:b/>`)));
    assert.deepEqual(bodyParagraphs(doc, content), ['Açı α β≤']);
    const greek = elementWithText(doc, content, 'α β≤');
    assert.equal(greek.getAttribute('bold'), 'true');
    assert.equal(greek.getAttribute('family'), 'Times New Roman');
    // The space is a space, not a symbol
    assert.deepEqual(findingsOf(parsed)[0], { code: 'symbols', count: 3, examples: ['Symbol 61 → α', 'Symbol 62 → β', 'Symbol A3 → ≤'] });
});

test('a w:sym in a run that names its symbol font, as LibreOffice writes it, is written in the text font', async () => {
    const libreOffice = sym('Wingdings', 'f0fe', '<w:rFonts w:eastAsia="Wingdings" w:cs="Wingdings" w:ascii="Wingdings" w:hAnsi="Wingdings"/>');
    const { doc, content, parsed } = await convertBody(p(libreOffice + r(' Hizmet sözleşmesi örneği')) + p(sym('Wingdings', 'F0FE') + r(' Word')),
        { styles: ARIAL_NORMAL });

    assert.deepEqual(bodyParagraphs(doc, content), ['☑ Hizmet sözleşmesi örneği', '☑ Word']);
    const boxes = [...doc.querySelectorAll('elements content[startOffset]')].filter(el => textOf(el, content) === '☑');
    assert.deepEqual(boxes.map(el => el.getAttribute('family')), ['Arial', 'Arial']);
    assert.deepEqual(findingsOf(parsed)[0], { code: 'symbols', count: 2, examples: ['Wingdings F0FE → ☑'] });
});

test('in a symbol-font run, a code its table doesn\'t list is left out and reported without an arrow; other characters are kept', async () => {
    // Wingdings lists neither ÿ (FF), its Windows logo, nor Ì (CC), an ornament; ☑ and ğ are already Unicode, so Word draws them from a fallback font
    const { doc, content, parsed } = await convertBody(p(r('[') + r('ÿ☑ğÌ o', wingdings) + r(']')));
    assert.deepEqual(bodyParagraphs(doc, content), ['[☑ğ □]']);
    const finding = findingsOf(parsed)[0];
    assert.equal(finding.code, 'symbols');
    assert.equal(finding.count, 4);
    assert.deepEqual(finding.examples, ['Wingdings FF', 'Wingdings F0FF', 'Wingdings CC']);
});

test('text in a font with no symbol table is written as it is, in that font', async () => {
    const { doc, content, parsed } = await convertBody(p(r('þo a', '<w:rFonts w:ascii="Webdings" w:hAnsi="Webdings"/>') + r(' düz', '<w:rFonts w:ascii="Arial"/>')));
    assert.deepEqual(bodyParagraphs(doc, content), ['þo a düz']);
    assert.equal(elementWithText(doc, content, 'þo a').getAttribute('family'), 'Webdings');
    assert.deepEqual(findingsOf(parsed), []);
});

test('the text font comes from the style chain under the symbol font: a character style, a paragraph style, the defaults', async () => {
    const styles = '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr></w:rPrDefault></w:docDefaults>' +
        ARIAL_NORMAL +
        '<w:style w:type="paragraph" w:styleId="Kutular"><w:name w:val="Kutular"/><w:basedOn w:val="Normal"/>' +
        `<w:rPr>${wingdings}</w:rPr></w:style>` +
        `<w:style w:type="character" w:styleId="Kutu"><w:name w:val="Kutu"/><w:rPr>${wingdings}</w:rPr></w:style>`;
    const { doc, content } = await convertBody(
        p(r('o', '<w:rStyle w:val="Kutu"/>') + r(' karakter stili')) +
        // The whole paragraph is in Wingdings: its ordinary text is read through the table too
        p(r('þ') + r(' ok', '<w:rFonts w:ascii="Georgia"/>'), '<w:pStyle w:val="Kutular"/>'), { styles });

    assert.deepEqual(bodyParagraphs(doc, content), ['□ karakter stili', '☑ ok']);
    assert.equal(elementWithText(doc, content, '□').getAttribute('family'), 'Arial');
    // Under the paragraph style's Wingdings: the document defaults
    assert.equal(elementWithText(doc, content, '☑').getAttribute('family'), 'Calibri');
    assert.equal(elementWithText(doc, content, ' ok').getAttribute('family'), 'Georgia');
    assert.deepEqual(families(doc).filter(family => SYMBOL_FAMILY.test(family)), []);
});

test('an empty paragraph whose mark is in a symbol font is written in the text font', async () => {
    const { doc } = await convertBody(p('', `<w:rPr>${wingdings}</w:rPr>`) + p(r('Son')), { styles: ARIAL_NORMAL });
    assert.deepEqual(families(doc).filter(family => SYMBOL_FAMILY.test(family)), []);
});

test('text typed in a symbol font in table cells, headers, footers and notes converts as in the body', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('Dipnotlu') + '<w:r><w:footnoteReference w:id="1"/></w:r>') +
        p(r('Son notlu') + '<w:r><w:endnoteReference w:id="1"/></w:r>') +
        tbl([p(r('þ', wingdings) + r(' Evet')), p(r('o', wingdings) + r(' Hayır'))]), {
            styles: ARIAL_NORMAL,
            sectPr: references,
            parts: [
                part('header', p(r('Büro ') + r('Ø', wingdings))),
                part('footer', p(r('p', symbolFont)))
            ],
            footnotes: { 1: p(r('ü', wingdings) + r(' onaylandı')) },
            endnotes: { 1: p(r('Seçim ') + r('ý', wingdings)) }
        });

    const cells = [...doc.querySelectorAll('cell paragraph')]
        .map(el => [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join(''));
    assert.deepEqual(cells, ['☑ Evet', '□ Hayır']);
    const texts = selector => [...doc.querySelectorAll(`${selector} content[startOffset]`)].map(el => textOf(el, content)).join('');
    assert.equal(texts('header'), 'Büro ➢');
    assert.equal(texts('footer'), 'π');
    assert.ok(content.includes('1. ✓ onaylandı'), content);
    assert.ok(content.includes('Seçim ☒'), content);
    assert.deepEqual(families(doc).filter(family => SYMBOL_FAMILY.test(family)), []);
    const symbols = findingsOf(parsed).find(finding => finding.code === 'symbols');
    assert.equal(symbols.count, 6);
    // Headers and footers are parsed first, then the body, each note where it is referenced
    assert.deepEqual(symbols.examples, ['Wingdings D8 → ➢', 'Symbol 70 → π', 'Wingdings FC → ✓']);
});

test('a link\'s conversion note shows its symbol-font text as the characters written', async () => {
    const { content, parsed } = await convertBody(p(
        '<w:fldSimple w:instr=" HYPERLINK &quot;https://ornek.example/ek&quot; ">' + r('þ', wingdings) + r(' Ek-1') + '</w:fldSimple>'));
    assert.ok(content.includes('☑ Ek-1'));
    assert.deepEqual(findingsOf(parsed).find(finding => finding.code === 'hyperlinks').examples, ['☑ Ek-1 → ornek.example/ek']);
});

test('in a symbol-font run whose high-ANSI font is a text font, only its ASCII characters are read through the table', async () => {
    // Word draws o (6F) in the ASCII font, Wingdings, and ç (E7) in the high-ANSI font, Arial (ECMA-376 Part 1, 17.3.2.26)
    const mixed = '<w:rFonts w:ascii="Wingdings" w:hAnsi="Arial"/>';
    const { content, parsed } = await convertBody(
        p(r('oç', mixed) + r(' Notlu') + '<w:r><w:footnoteReference w:id="1"/></w:r>'), {
            footnotes: { 1: p(r('oç', mixed)) }
        });

    assert.ok(content.includes('□ç Notlu'), content);
    assert.ok(content.includes('1. □ç'), content);
    assert.deepEqual(findingsOf(parsed).find(finding => finding.code === 'symbols'), { code: 'symbols', count: 2, examples: ['Wingdings 6F → □'] });
});

test('the arrows, faces and letterhead signs of Wingdings, and Symbol\'s marks, become their characters', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('Bedel 10.000 ') + sym('Wingdings', 'F0E0') + r(' 12.000 ') + sym('Wingdings', 'F0DF') + sym('Wingdings', 'F04A') + sym('Wingdings', 'F04C')) +
        p(sym('Wingdings', 'F028') + sym('Wingdings', 'F02A') + sym('Wingdings', 'F046') + sym('Wingdings', 'F022') + sym('Wingdings', 'F03F')) +
        p(sym('Wingdings', 'F081') + sym('Wingdings', 'F08A') + sym('Wingdings', 'F08C') + sym('Wingdings 2', 'F06A') + sym('Wingdings 2', 'F0A3')) +
        p(['F0D2', 'F0D3', 'F0D4', 'F0E2', 'F0E3', 'F0E4'].map(code => sym('Symbol', code)).join('')));
    assert.deepEqual(bodyParagraphs(doc, content), ['Bedel 10.000 → 12.000 ←☺☹', '☎✉☞✂✍', '①⑩❶①□', '®©™®©™']);
    assert.equal(findingsOf(parsed)[0].count, 20);
});

test('a w:sym whose code is already Unicode is written as that character, in its own text font', async () => {
    const { doc, content, parsed } = await convertBody(p(
        r('Madde ') + sym('Times New Roman', '00A7') + r('5 ') + sym('Segoe UI Symbol', '2610') + sym('Arial', '20BA') + r('100 m') +
        sym('Symbol', '2265') + sym('Wingdings', '2192')));
    assert.deepEqual(bodyParagraphs(doc, content), ['Madde §5 ☐₺100 m≥→']);
    assert.equal(elementWithText(doc, content, '₺').getAttribute('family'), 'Arial');
    assert.equal(findingsOf(parsed)[0].examples[0], 'Times New Roman 00A7 → §');
    // A low code in a font of pictures isn't the letter of that code, and a private code has no character
    const unknown = await convertBody(p(r('A') + sym('Webdings', '0061') + sym('Wingdings 3', '0062') + sym('Arial', 'F041') + sym('Arial', 'D83D') + r('B')));
    assert.deepEqual(bodyParagraphs(unknown.doc, unknown.content), ['AB']);
});
