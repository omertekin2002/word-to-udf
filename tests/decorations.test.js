const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf } = require('./helpers');

// Character borders (w:rPr/w:bdr), text effects (w:emboss, w:imprint, w:outline, w:shadow) and
// emphasis marks (w:em), page borders (w:pgBorders) and line numbering (w:lnNumType), and vertical
// cell text (w:tcPr/w:textDirection). Docs.md has none of them, so nothing new is written: each is
// reported (characterBorders, textEffects, pageDecorations, verticalText). A column break
// (w:br w:type="column") in a document with no multi-column section starts a new page, as in Word.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const style = (type, id, { pPr = '', rPr = '' } = {}) => `<w:style w:type="${type}" w:styleId="${id}"><w:name w:val="${id}"/>` +
    `${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}</w:style>`;
const docDefaults = rPr => `<w:docDefaults><w:rPrDefault><w:rPr>${rPr}</w:rPr></w:rPrDefault></w:docDefaults>`;
const tbl = cells => '<w:tbl><w:tblGrid>' + cells.map(() => '<w:gridCol w:w="4000"/>').join('') + '</w:tblGrid>' +
    `<w:tr>${cells.map(({ tcPr = '', inner }) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${tcPr}</w:tcPr>${inner}</w:tc>`).join('')}</w:tr></w:tbl>`;

const BORDER = '<w:bdr w:val="single" w:sz="4" w:space="0" w:color="auto"/>';
const PAGE_BORDERS = edge => '<w:pgBorders w:offsetFrom="page">' +
    ['top', 'left', 'bottom', 'right'].map(name => `<w:${name} w:val="${name === edge ? 'single' : 'none'}" w:sz="4" w:space="24" w:color="auto"/>`).join('') +
    '</w:pgBorders>';
const COLUMN_BREAK = '<w:r><w:t>Önce</w:t><w:br w:type="column"/><w:t>Sonra</w:t></w:r>';
const PAGE_BREAK = '<w:r><w:t>Önce</w:t><w:br w:type="page"/><w:t>Sonra</w:t></w:r>';
const LINE_BREAK = '<w:r><w:t>Önce</w:t><w:br/><w:t>Sonra</w:t></w:r>';
const TWO_COLUMNS = '<w:cols w:num="2" w:space="720"/>';
// A floating text box the way Word writes it, DrawingML with a VML fallback
const textBox = inner => '<w:r><mc:AlternateContent>' +
    '<mc:Choice Requires="wps"><w:drawing><wp:anchor><wp:extent cx="914400" cy="914400"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    `<wps:wsp><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp>` +
    '</a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>' +
    `<mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback>` +
    '</mc:AlternateContent></w:r>';
// A default header part and its reference in the final section
const header = inner => ({
    parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner }],
    sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>'
});
const FRAME = '<w:framePr w:w="3000" w:h="1000" w:wrap="around" w:hAnchor="page" w:x="7000" w:y="1500"/>';

// The parser runs in its own realm; copy its values into this one so deepEqual can compare them
const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);
const occurrences = (parsed, code) => (finding(parsed, code) || { occurrences: [] }).occurrences;
const codes = parsed => plain(parsed.findings).map(f => f.code);

/** The body's elements in order: 'page-break', or a paragraph's or table's text */
const order = ({ doc, content }) => [...doc.querySelector('elements').children].map(el => el.localName === 'page-break'
    ? 'page-break'
    : [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join(''));

// The attributes of the one <content> whose text is text (offsets left out)
const attrs = (doc, content, text) => {
    const all = [...doc.querySelectorAll('content')].filter(el => textOf(el, content) === text);
    assert.equal(all.length, 1, `one <content> for ${text}`);
    return Object.fromEntries([...all[0].attributes]
        .filter(a => !['startOffset', 'length'].includes(a.name)).map(a => [a.name, a.value]));
};
const PLAIN = { family: 'Times New Roman', size: '12' };

// Character borders

test('the issue\'s reproduction: a boxed file number is reported as characterBorders at its paragraph, and written plainly', async () => {
    const { doc, content, parsed } = await convertBody(p(r('Önce')) + p(r('Esas No: ') + r('2026/123', BORDER)));
    assert.deepEqual(occurrences(parsed, 'characterBorders'),
        [{ example: 'Esas No: 2026/123', location: { kind: 'paragraph', paragraph: 2 } }]);
    assert.deepEqual(codes(parsed), ['characterBorders']);
    assert.deepEqual(attrs(doc, content, '2026/123'), PLAIN);
});

test('a character border set through a character style, a paragraph style or the document defaults is reported', async () => {
    const styles = style('character', 'Kutulu', { rPr: BORDER }) + style('paragraph', 'KutuluParagraf', { rPr: BORDER });
    for (const [body, options] of [
        [p(r('Karakter stili', '<w:rStyle w:val="Kutulu"/>')), { styles }],
        [p(r('Paragraf stili'), '<w:pStyle w:val="KutuluParagraf"/>'), { styles }],
        [p(r('Varsayılan')), { styles: docDefaults(BORDER) }]
    ]) {
        const { parsed } = await convertBody(body, options);
        assert.equal(occurrences(parsed, 'characterBorders').length, 1, body);
    }
});

test('a character border that draws nothing, one a later layer removes, and hidden, deleted or whitespace-only bordered text are not reported', async () => {
    const styles = style('character', 'Kutulu', { rPr: BORDER });
    for (const body of [
        p(r('Yok', '<w:bdr w:val="none" w:sz="4" w:space="0" w:color="auto"/>')),
        p(r('Nil', '<w:bdr w:val="nil"/>')),
        p(r('Kaldırıldı', '<w:rStyle w:val="Kutulu"/><w:bdr w:val="none"/>')),
        p(r('Görünür') + r('Gizli', BORDER + '<w:vanish/>')),
        p(r('Kalan') + `<w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:rPr>${BORDER}</w:rPr><w:delText>Silinen</w:delText></w:r></w:del>`),
        p(r('Metin') + r('   ', BORDER))
    ]) {
        const { parsed } = await convertBody(body, { styles });
        assert.deepEqual(occurrences(parsed, 'characterBorders'), [], body);
    }
});

test('a paragraph with several bordered runs is reported once, and bordered or embossed text in a footnote at its reference', async () => {
    const { parsed } = await convertBody(
        p(r('Bir', BORDER) + r(' ve ') + r('İki', BORDER)) +
        p(r('Metin') + '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>'),
        { footnotes: { 1: p(r('Dipnotta ') + r('kutu', BORDER)) + p(r('Kabartma', '<w:emboss/>')) } });
    assert.deepEqual(occurrences(parsed, 'characterBorders'), [
        { example: 'Bir ve İki', location: { kind: 'paragraph', paragraph: 1 } },
        { example: 'Dipnotta kutu', location: { kind: 'paragraph', paragraph: 2, note: { kind: 'footnote' } } }
    ]);
    assert.deepEqual(occurrences(parsed, 'textEffects'),
        [{ example: 'Kabartma', location: { kind: 'paragraph', paragraph: 2, note: { kind: 'footnote' } } }]);
});

// Text effects and emphasis marks

test('each text effect and an emphasis mark is reported as textEffects, and the text is written plainly', async () => {
    for (const rPr of ['<w:emboss/>', '<w:imprint/>', '<w:outline/>', '<w:shadow/>', '<w:em w:val="dot"/>',
        '<w:em w:val="comma"/>', '<w:emboss w:val="true"/>']) {
        const { doc, content, parsed } = await convertBody(p(r('Önemli', rPr)));
        assert.deepEqual(occurrences(parsed, 'textEffects'),
            [{ example: 'Önemli', location: { kind: 'paragraph', paragraph: 1 } }], rPr);
        assert.deepEqual(codes(parsed), ['textEffects'], rPr);
        assert.deepEqual(attrs(doc, content, 'Önemli'), PLAIN, rPr);
    }
});

test('a text effect turned off, the emphasis mark none, and an effect a style turns on and the run turns off are not reported', async () => {
    const styles = style('character', 'Kabartma', { rPr: '<w:emboss/><w:em w:val="dot"/>' });
    for (const rPr of ['<w:emboss w:val="0"/>', '<w:shadow w:val="false"/>', '<w:em w:val="none"/>',
        '<w:rStyle w:val="Kabartma"/><w:emboss w:val="0"/><w:em w:val="none"/>']) {
        const { parsed } = await convertBody(p(r('Düz', rPr)), { styles });
        assert.deepEqual(occurrences(parsed, 'textEffects'), [], rPr);
    }
});

test('text effects resolve through the styles and toggle like bold: on in both the paragraph and the character style is off', async () => {
    const styles = style('character', 'Gölge', { rPr: '<w:shadow/>' }) + style('paragraph', 'GölgeParagraf', { rPr: '<w:shadow/>' }) +
        style('character', 'Vurgu', { rPr: '<w:em w:val="underDot"/>' });
    const reported = async (body, options = { styles }) => occurrences((await convertBody(body, options)).parsed, 'textEffects').length;
    assert.equal(await reported(p(r('Karakter', '<w:rStyle w:val="Gölge"/>'))), 1);
    assert.equal(await reported(p(r('Paragraf'), '<w:pStyle w:val="GölgeParagraf"/>')), 1);
    assert.equal(await reported(p(r('İkisi', '<w:rStyle w:val="Gölge"/>'), '<w:pStyle w:val="GölgeParagraf"/>')), 0);
    assert.equal(await reported(p(r('Vurgu', '<w:rStyle w:val="Vurgu"/>'))), 1);
    assert.equal(await reported(p(r('Varsayılan')), { styles: docDefaults('<w:outline/>') }), 1);
    // Hidden text with an effect is hiddenText, not textEffects
    assert.equal(await reported(p(r('Görünür') + r('Gizli', '<w:outline/><w:vanish/>'))), 0);
});

// Page borders and line numbers

test('a page border or line numbers in the final section give one document-level pageDecorations note', async () => {
    for (const sectPr of [PAGE_BORDERS('top'), PAGE_BORDERS('right'), '<w:lnNumType w:countBy="1" w:restart="newPage"/>',
        '<w:lnNumType w:countBy="5"/>', PAGE_BORDERS('left') + '<w:lnNumType w:countBy="1"/>']) {
        const { doc, content, parsed } = await convertBody(p(r('Metin')), { sectPr });
        assert.deepEqual(plain(parsed.findings), [{ code: 'pageDecorations', count: 1, examples: [],
            occurrences: [{ example: '', location: { kind: 'document' } }] }], sectPr);
        assert.deepEqual(order({ doc, content }), ['Metin']);
    }
});

test('a section break with a page border or line numbers gives the note too, once for the whole document', async () => {
    const sectionBreak = inner => `<w:sectPr><w:type w:val="continuous"/>${inner}</w:sectPr>`;
    for (const [inner, sectPr] of [
        [PAGE_BORDERS('bottom'), ''],
        ['<w:lnNumType w:countBy="1"/>', ''],
        [PAGE_BORDERS('top'), '<w:lnNumType w:countBy="1"/>']
    ]) {
        const { parsed } = await convertBody(p(r('Birinci'), sectionBreak(inner)) + p(r('İkinci')), { sectPr });
        assert.deepEqual(occurrences(parsed, 'pageDecorations'), [{ example: '', location: { kind: 'document' } }], inner);
    }
});

test('a page color or picture the document shows behind its pages gives the pageDecorations note', async () => {
    const shown = '<w:displayBackgroundShape/>';
    const picture = '<w:background w:color="FFFFFF"><v:background><v:fill r:id="rIdPage" type="frame"/></v:background></w:background>';
    for (const [background, settings, expected] of [
        ['<w:background w:color="FFFF00"/>', shown, ['pageDecorations']],
        [picture, shown, ['pageDecorations']],
        // Not shown, or nothing to see
        ['<w:background w:color="FFFF00"/>', undefined, []],
        ['<w:background w:color="FFFF00"/>', '<w:displayBackgroundShape w:val="0"/>', []],
        ['<w:background w:color="FFFFFF"/>', shown, []],
        ['<w:background w:color="auto"/>', shown, []],
        ['', shown, []]
    ]) {
        const { parsed, xml } = await convertBody(p(r('Metin')), { background, settings });
        assert.deepEqual(codes(parsed), expected, background);
        assert.ok(!xml.includes('bgImage'));
    }
});

test('line numbering without a count and page borders that draw nothing are not reported', async () => {
    const hidden = '<w:pgBorders>' + ['top', 'left', 'bottom', 'right'].map((name, i) =>
        `<w:${name} w:val="${i % 2 ? 'nil' : 'none'}"/>`).join('') + '</w:pgBorders>';
    for (const sectPr of ['<w:lnNumType/>', '<w:lnNumType w:countBy="0"/>', '<w:lnNumType w:restart="continuous"/>', hidden, '<w:pgBorders/>']) {
        const { parsed } = await convertBody(p(r('Metin')), { sectPr });
        assert.deepEqual(codes(parsed), [], sectPr);
    }
});

// Vertical cell text

test('a cell whose text runs vertically is reported as verticalText at its table, row and cell, and written horizontally', async () => {
    for (const direction of ['btLr', 'tbRl', 'tbRlV', 'tbLrV', 'lr', 'rl', 'rlV', 'lrV']) {
        const { doc, content, parsed } = await convertBody(tbl([
            { inner: p(r('Taraf')) },
            { tcPr: `<w:textDirection w:val="${direction}"/>`, inner: p(r('Dikey başlık')) }
        ]));
        assert.deepEqual(occurrences(parsed, 'verticalText'),
            [{ example: 'Dikey başlık', location: { kind: 'cell', table: 1, row: 1, cell: 2 } }], direction);
        assert.deepEqual(codes(parsed), ['verticalText'], direction);
        assert.deepEqual(attrs(doc, content, 'Dikey başlık'), PLAIN);
    }
});

test('a horizontal text direction, and a vertical cell with no text, are not reported', async () => {
    for (const [direction, inner] of [['lrTb', p(r('Yatay'))], ['tb', p(r('Yatay'))], ['lrTbV', p(r('Yatay'))], ['tbV', p(r('Yatay'))],
        ['btLr', p('')], ['btLr', p(r('   '))]]) {
        const { parsed } = await convertBody(tbl([{ tcPr: `<w:textDirection w:val="${direction}"/>`, inner }]));
        assert.deepEqual(codes(parsed), [], direction);
    }
});

// Column breaks

test('the issue\'s reproduction: a column break in a one-column document starts a new page, exactly as a page break, with no note', async () => {
    const column = await convertBody(p(COLUMN_BREAK));
    const page = await convertBody(p(PAGE_BREAK));
    assert.deepEqual(order(column), ['Önce', 'page-break', 'Sonra']);
    assert.equal(column.xml, page.xml);
    assert.deepEqual(codes(column.parsed), []);
    // A section with one column (w:num="1") is a one-column section
    const one = await convertBody(p(COLUMN_BREAK), { sectPr: '<w:cols w:space="720"/>' });
    assert.deepEqual(order(one), ['Önce', 'page-break', 'Sonra']);
});

test('a column break in a table cell is written as a page break is there', async () => {
    const column = await convertBody(tbl([{ inner: p(COLUMN_BREAK) }]));
    const page = await convertBody(tbl([{ inner: p(PAGE_BREAK) }]));
    assert.equal(column.xml, page.xml);
});

test('a column break in a section with several columns stays a line break, and the sectionLayout note still appears', async () => {
    const line = await convertBody(p(LINE_BREAK), { sectPr: TWO_COLUMNS });
    const final = await convertBody(p(COLUMN_BREAK), { sectPr: TWO_COLUMNS });
    assert.deepEqual(order(final), ['Önce\nSonra']);
    assert.equal(final.xml, line.xml);
    assert.deepEqual(codes(final.parsed), ['sectionLayout']);
    // Columns in another section don't matter
    const earlier = await convertBody(
        p(r('Sütunlu'), `<w:sectPr>${TWO_COLUMNS}</w:sectPr>`) + p(COLUMN_BREAK), { sectPr: '<w:type w:val="continuous"/>' });
    assert.deepEqual(order(earlier), ['Sütunlu', 'Önce', 'page-break', 'Sonra']);
    assert.deepEqual(codes(earlier.parsed), ['sectionLayout']);
});

test('a column break in a footnote stays a line break', async () => {
    const reference = p(r('Metin') + '<w:r><w:footnoteReference w:id="1"/></w:r>');
    const column = await convertBody(reference, { footnotes: { 1: p(COLUMN_BREAK) } });
    const line = await convertBody(reference, { footnotes: { 1: p(LINE_BREAK) } });
    assert.equal(column.xml, line.xml);
});

test('a column break in a header, a text box or a frame stays a line break, as it was', async () => {
    for (const [name, column, line] of [
        ['header', [p(r('Gövde')), header(p(COLUMN_BREAK))], [p(r('Gövde')), header(p(LINE_BREAK))]],
        ['text box', [p(r('Gövde') + textBox(p(COLUMN_BREAK)))], [p(r('Gövde') + textBox(p(LINE_BREAK)))]],
        ['frame', [p(COLUMN_BREAK, FRAME)], [p(LINE_BREAK, FRAME)]]
    ]) {
        const converted = await convertBody(...column);
        assert.equal(converted.xml, (await convertBody(...line)).xml, name);
        assert.ok(!converted.xml.includes('page-break'), name);
    }
    const { parsed } = await convertBody(p(r('Gövde')), header(p(COLUMN_BREAK)));
    assert.deepEqual(plain(parsed.header[0].runs).map(item => item.type === 'text' ? item.text : item.type), ['Önce', 'break', 'Sonra']);
});
