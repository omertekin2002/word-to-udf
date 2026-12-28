const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries, assertOffsetsInBounds } = require('./helpers');

// The UDF gives only table cells borders and a fill, so a bordered or shaded paragraph of the body is
// written as a table row that draws them

const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (runs, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`;
const edge = (name, val = 'single', size = 8, color = 'auto') => `<w:${name} w:val="${val}" w:sz="${size}" w:space="1" w:color="${color}"/>`;
const pBdr = (...edges) => `<w:pBdr>${edges.join('')}</w:pBdr>`;
const BOX = pBdr(edge('top'), edge('left'), edge('bottom'), edge('right'));
const shd = fill => `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
const GREY = shd('D9D9D9');
const TABLE = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${p(r('hücre'))}</w:tc></w:tr></w:tbl>`;
const LINE = { borderStyle: 'borderStyle-solid', borderWidth: '1.0', borderColor: '-16777216' };

const attributes = el => Object.fromEntries([...el.attributes].map(({ name, value }) => [name, value]));
const textIn = (el, content) => [...el.querySelectorAll('content')].map(item => textOf(item, content)).join('');
/** The body's blocks: a paragraph's text, or each cell of a table as [its attributes, its text], by row */
const blocks = ({ doc, content }) => [...doc.querySelector('elements').children]
    .filter(el => ['paragraph', 'table'].includes(el.tagName))
    .map(el => (el.tagName === 'paragraph' ? textIn(el, content)
        : [...el.querySelectorAll('row')].map(row => [...row.querySelectorAll('cell')].map(cell => [attributes(cell), textIn(cell, content)]))));
const summaries = result => findingSummaries(result.parsed.findings).map(({ code, examples }) => [code, examples]);

test('a boxed line, a grey bar and a ruled heading are drawn by one-cell tables', async () => {
    const result = await convertBody(
        p(r('DURUŞMA TALEPLİDİR'), BOX + '<w:jc w:val="center"/>') + p(r('Metin')) +
        p(r('AÇIKLAMALAR'), GREY) + p(r('Metin')) +
        p(r('Başlık'), pBdr(edge('bottom', 'double', 4, 'FF0000'))) + p(r('Son')));

    assert.deepEqual(blocks(result), [
        [[[LINE, 'DURUŞMA TALEPLİDİR']]], 'Metin',
        [[[{ fillColor: '-2500135' }, 'AÇIKLAMALAR']]], 'Metin',
        [[[{ borderSpec: '4', borderStyle: 'borderStyle-double', borderWidth: '0.5', borderColor: '-65536' }, 'Başlık']]], 'Son'
    ]);
    const [box, bar] = result.doc.querySelectorAll('table');
    assert.equal(box.querySelector('paragraph').getAttribute('Alignment'), '1');
    assert.equal(box.getAttribute('columnCount'), '1');
    assert.equal(bar.getAttribute('border'), 'borderNone');
    assert.deepEqual(summaries(result), [['paragraphBoxes', ['DURUŞMA TALEPLİDİR', 'AÇIKLAMALAR', 'Başlık']]]);
    assertOffsetsInBounds(result);
});

test('consecutive paragraphs with the same borders share one box, a row each; other borders make their own', async () => {
    const between = pBdr(edge('top'), edge('left'), edge('bottom'), edge('right'), edge('between'));
    const result = await convertBody(p(r('A'), BOX) + p(r('B'), BOX) + p(r('C'), BOX) +
        p(r('D'), GREY) + p(r('E'), between) + p(r('F'), between) + p(r('Son')));

    assert.deepEqual(blocks(result), [[
        [[{ borderSpec: '11', ...LINE }, 'A']], [[{ borderSpec: '10', ...LINE }, 'B']], [[{ borderSpec: '14', ...LINE }, 'C']],
        [[{ fillColor: '-2500135', border: 'borderNone' }, 'D']],
        [[LINE, 'E']], [[{ borderSpec: '14', ...LINE }, 'F']]
    ], 'Son']);
});

test('the space around a box goes to the paragraphs beside it, the space inside stays', async () => {
    const spacing = '<w:spacing w:before="200" w:after="100"/>';
    const result = await convertBody(p(r('Önce'), '<w:spacing w:after="60"/>') + p(r('A'), BOX + spacing) + p(r('B'), BOX + spacing) +
        p(r('Sonra'), '<w:spacing w:before="160"/>'));
    const space = text => {
        const el = [...result.doc.querySelectorAll('content')].find(item => textOf(item, result.content) === text).closest('paragraph');
        return ['SpaceAbove', 'SpaceBelow'].map(name => Number(el.getAttribute(name) || 0));
    };
    // Word leaves the larger of the two spaces: 10 pt over A and between A and B, 8 pt under B
    assert.deepEqual([space('Önce'), space('A'), space('B'), space('Sonra')], [[0, 10], [0, 5], [5, 0], [8, 0]]);
});

/** The body's blocks in order: a paragraph's text with its spaces above and below and font size, a table's rows alike */
const spaces = result => {
    const of = el => [textIn(el, result.content), ...['SpaceAbove', 'SpaceBelow'].map(name => Number(el.getAttribute(name) || 0)), Number(el.querySelector('content').getAttribute('size'))];
    return [...result.doc.querySelector('elements').children].map(el => (el.tagName === 'paragraph' ? of(el)
        : el.tagName === 'table' ? [...el.querySelectorAll('paragraph')].map(of) : el.tagName));
};
const spacing = (before, after) => `<w:spacing w:before="${before * 20}" w:after="${after * 20}"/>`;

test('the space over a box that opens the document or a page is an empty paragraph, not part of the box', async () => {
    const BREAK = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
    for (const look of [BOX, GREY]) {
        const first = await convertBody(p(r('Kutu'), look + spacing(120, 0)) + p(r('Son')));
        assert.deepEqual(spaces(first), [['\u200B', 0, 117.7, 2], [['Kutu', 0, 0, 12]], ['Son', 0, 0, 12]]);
        assertOffsetsInBounds(first);

        const after = await convertBody(p(r('Metin')) + BREAK + p(r('Kutu'), look + spacing(60, 0)) + p(r('Son')));
        assert.deepEqual(spaces(after), [['Metin', 0, 0, 12], 'page-break', ['\u200B', 0, 57.7, 2], [['Kutu', 0, 0, 12]], ['Son', 0, 0, 12]]);

        const before = await convertBody(p(r('Metin')) + p(r('Kutu'), `<w:pageBreakBefore/>${look}${spacing(60, 0)}`) + p(r('Son')));
        assert.deepEqual(spaces(before), spaces(after));
    }
    // One as small as the empty paragraph's own line is left out
    assert.deepEqual(spaces(await convertBody(p(r('Kutu'), BOX + spacing(2, 0)) + p(r('Son')))), [[['Kutu', 0, 0, 12]], ['Son', 0, 0, 12]]);
});

test('the space under a box that ends a page or the document shows nothing, and isn\'t part of the box', async () => {
    const last = await convertBody(p(r('Metin')) + p(r('Kutu'), BOX + spacing(0, 60)));
    assert.deepEqual(spaces(last), [['Metin', 0, 0, 12], [['Kutu', 0, 0, 12]], ['\u200B', 0, 0, 12]]);
    const page = await convertBody(p(r('Kutu'), GREY + spacing(0, 60)) + '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' + p(r('Son')));
    assert.deepEqual(spaces(page), [[['Kutu', 0, 0, 12]], 'page-break', ['Son', 0, 0, 12]]);
});

test('different boxes with a space between them are tables apart; one box keeps the space in it', async () => {
    const apart = async (one, other) => spaces(await convertBody(p(r('A'), one + spacing(0, 24)) + p(r('B'), other + spacing(12, 0)) + p(r('Son'))));
    const parted = [[['A', 0, 0, 12]], ['\u200B', 0, 21.7, 2], [['B', 0, 0, 12]], ['Son', 0, 0, 12]];
    const thick = pBdr(...['top', 'left', 'bottom', 'right'].map(name => edge(name, 'single', 24)));
    assert.deepEqual(await apart(GREY, BOX), parted);
    assert.deepEqual(await apart(BOX, thick), parted);
    assert.deepEqual(await apart(GREY, shd('1F3864')), parted);

    const joined = [[['A', 0, 24, 12], ['B', 0, 0, 12]], ['Son', 0, 0, 12]];
    assert.deepEqual(await apart(BOX, BOX), joined);
    assert.deepEqual(await apart(GREY, GREY), joined);
    assert.deepEqual(await apart(BOX, BOX + GREY), joined);

    // Each keeps its own indent, and its own note
    const result = await convertBody(p(r('A'), `${BOX}${spacing(0, 24)}<w:ind w:left="720"/>`) + p(r('B'), `${BOX}<w:ind w:left="1440"/>`) + p(r('Son')));
    assert.deepEqual([...result.doc.querySelectorAll('table')].map(table => table.getAttribute('columnSpans').split(',')[0]), ['36', '72']);
    assert.deepEqual(summaries(result), [['paragraphBoxes', ['A', 'B']]]);
    assertOffsetsInBounds(result);
});

test('an indented box has empty columns beside it, unless a tab needs the indent', async () => {
    const indent = '<w:ind w:left="720" w:right="1440"/>';
    const result = await convertBody(p(r('Girintili'), BOX + indent) + p(r('Düz')) + p(r('Ad:') + '<w:r><w:tab/></w:r>' + r('Soyad'), BOX + indent) + p(r('Son')));
    const [box, tabbed] = result.doc.querySelectorAll('table');

    const widths = box.getAttribute('columnSpans').split(',').map(Number);
    assert.deepEqual([widths[0], widths[2]], [36, 72]);
    const cells = [...box.querySelectorAll('cell')];
    assert.deepEqual(cells.map(cell => cell.getAttribute('border')), ['borderNone', null, 'borderNone']);
    assert.equal(Number(cells[1].querySelector('paragraph').getAttribute('LeftIndent')), 0);
    assert.equal(Number(cells[1].querySelector('paragraph').getAttribute('RightIndent')), 0);

    assert.equal(tabbed.getAttribute('columnCount'), '1');
    assert.equal(Number(tabbed.querySelector('paragraph').getAttribute('LeftIndent')), 36);
});

test('white text on a dark bar needs no color behind its letters once the bar is written', async () => {
    const { doc } = await convertBody(p(r('BAŞLIK', '<w:color w:val="FFFFFF"/>'), shd('1F3864')) + p(r('Son')));
    const text = doc.querySelector('cell content');
    assert.equal(text.getAttribute('foreground'), '-1');
    assert.equal(text.getAttribute('background'), null);
});

test('a document that ends in a box gets an empty paragraph after it, and an empty ruled paragraph draws its line', async () => {
    const result = await convertBody(p(r('Metin')) + p('', pBdr(edge('bottom'))));
    const [text, table, last] = blocks(result);
    assert.equal(text, 'Metin');
    assert.equal(table[0][0][0].borderSpec, '4');
    // The zero-width space an empty paragraph is written with
    assert.equal(last, '\u200B');

    // A section break in the last paragraph gives a page break with nothing after it
    const section = await convertBody(p(r('Metin')) + p(r('Kutu'), BOX + '<w:sectPr/>'));
    assert.equal(blocks(section).length, 3);
    assert.equal(blocks(section)[2], '\u200B');
});

test('a boxed paragraph that Accept All removes gives no note', async () => {
    const removed = p('<w:del w:id="1" w:author="a"><w:r><w:delText>silinen</w:delText></w:r></w:del>',
        `${BOX}${GREY}<w:rPr><w:del w:id="2" w:author="a"/></w:rPr>`);
    const result = await convertBody(removed + p(r('Son')));
    assert.deepEqual(blocks(result), ['Son']);
    assert.deepEqual(summaries(result).map(([code]) => code), ['trackedChanges']);
});

test('what a cell can\'t hold as the body does is written as before, with its note', async () => {
    const plain = async (body, options) => {
        const result = await convertBody(body, options);
        assert.deepEqual(blocks(result).filter(block => typeof block !== 'string' && !JSON.stringify(block).includes('hücre')), [], body.slice(0, 80));
        return summaries(result).map(([code]) => code).filter(code => code.startsWith('paragraph'));
    };
    // Beside a table, which the box's table would touch
    assert.deepEqual(await plain(p(r('Üst'), BOX) + TABLE + p(r('Alt'), GREY) + p(r('Son'))), ['paragraphBorders', 'paragraphShading']);
    // A page break inside it, a tab stop at the right margin (the text is 524 pt wide), a bar beside it, and more than half a page
    assert.deepEqual(await plain(p(r('A') + '<w:r><w:br w:type="page"/></w:r>' + r('B'), BOX) + p(r('Son'))), ['paragraphBorders']);
    assert.deepEqual(await plain(p(r('A') + '<w:r><w:tab/></w:r>' + r('B'), BOX + '<w:tabs><w:tab w:val="right" w:pos="10400"/></w:tabs>') + p(r('Son'))), ['paragraphBorders']);
    assert.deepEqual(await plain(p(r('A'), pBdr(edge('bar'))) + p(r('Son'))), ['paragraphBorders']);
    assert.deepEqual(await plain(p(r('uzun metin '.repeat(200)), BOX) + p(r('Son'))), ['paragraphBorders']);
    // Few letters, but as high as a page: by its line breaks, or by their size
    assert.deepEqual(await plain(p(`${r('satır')}<w:r><w:br/></w:r>`.repeat(40), BOX) + p(r('Son'))), ['paragraphBorders']);
    assert.deepEqual(await plain(p(r('büyük yazı '.repeat(30), '<w:sz w:val="96"/>'), BOX) + p(r('Son'))), ['paragraphBorders']);
    // White on a white page shows nothing, so nothing is lost
    assert.deepEqual(await plain(p(r('A'), shd('FFFFFF')) + p(r('Son'))), []);
    // A list item keeps its list
    assert.deepEqual(await plain(p(r('Madde'), `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${GREY}`) + p(r('Son')), {
        numbering: '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
            '<w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
    }), ['paragraphShading']);
});

test('a line with a tab that ends at the right margin keeps its place on it, as a cell would break it', async () => {
    // The text is 453.5 pt wide, a cell's 10.8 pt less
    const sectPr = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1418" w:right="1418" w:bottom="1418" w:left="1418"/>';
    const TAB = '<w:r><w:tab/></w:r>';
    const LINE_UNDER = pBdr(edge('bottom'));
    const row = (at, look = LINE_UNDER) => p(r('Dava özeti') + TAB + r('2026/000117-Ö'), `${look}<w:tabs><w:tab w:val="left" w:pos="${at * 20}"/></w:tabs>`);
    const codes = async body => summaries(await convertBody(body + p(r('Son')), { sectPr })).map(([code, examples]) => [code, examples.length]);

    // Well inside, in the last 10.8 pt, and where the page breaks it too
    assert.deepEqual(await codes(row(355)), [['paragraphBoxes', 1]]);
    assert.deepEqual(await codes(row(372)), [['paragraphBorders', 1]]);
    assert.deepEqual(await codes(row(372, GREY)), [['paragraphShading', 1]]);
    assert.deepEqual(await codes(row(395)), [['paragraphBoxes', 1]]);
    // Default stops, every 36 pt: a date from 396 pt on
    assert.deepEqual(await codes(p(r('Tarih') + TAB.repeat(11) + r('05.06.2026'), LINE_UNDER)), [['paragraphBorders', 1]]);
    assert.deepEqual(await codes(p(r('Tarih') + TAB.repeat(10) + r('05.06.2026'), LINE_UNDER)), [['paragraphBoxes', 1]]);
    // Any of its lines counts; prose that goes on over more lines may take one more
    assert.deepEqual(await codes(p(r('Üst satır') + '<w:r><w:br/></w:r>' + r('Tarih') + TAB.repeat(11) + r('05.06.2026'), LINE_UNDER)), [['paragraphBorders', 1]]);
    assert.deepEqual(await codes(p(r('Konu:') + TAB + r('uzun bir açıklama '.repeat(20)), BOX)), [['paragraphBoxes', 1]]);
    // A line without a tab may break, as in a paragraph without any
    const full = r('KONU: kısa') + '<w:r><w:br/></w:r>' + r('x'.repeat(74));
    assert.deepEqual(await codes(p(full, BOX)), [['paragraphBoxes', 1]]);
    assert.deepEqual(await codes(p(r('KONU') + TAB + full, BOX)), [['paragraphBoxes', 1]]);
    // One frame around several paragraphs isn't drawn in part
    assert.deepEqual(await codes(p(r('A'), BOX) + row(372, BOX) + p(r('B'), BOX) + p(r('C'), GREY)), [['paragraphBorders', 3], ['paragraphBoxes', 1]]);
    // Nor around a stop at the margin; a line under all three would else stand under the first, too
    const atMargin = look => p(r('Esas 1') + TAB + r('Karar 2'), `${look}<w:tabs><w:tab w:val="right" w:pos="9070"/></w:tabs>`);
    for (const look of [BOX, LINE_UNDER]) {
        assert.deepEqual(await codes(p(r('A'), look) + atMargin(look) + p(r('B'), look)), [['paragraphBorders', 3]]);
    }
});

test('beside a table only the box that would touch it isn\'t drawn', async () => {
    const thick = pBdr(...['top', 'left', 'bottom', 'right'].map(name => edge(name, 'single', 24)));
    const shape = result => blocks(result).map(block => (typeof block === 'string' ? block : block.map(row => row.map(([, text]) => text).join('|')).join('/')));
    const codes = result => summaries(result).filter(([code]) => /^paragraph/.test(code));

    const after = await convertBody(TABLE + p(r('A'), BOX + spacing(0, 6)) + p(r('B'), BOX + spacing(0, 6)) + p(r('C'), thick + spacing(0, 6)) + p(r('D'), GREY) + p(r('Son')));
    assert.deepEqual(shape(after), ['hücre', 'A', 'B', 'C', '\u200B', 'D', 'Son']);
    assert.equal(after.doc.querySelectorAll('elements > table').length, 3);
    assert.deepEqual(codes(after), [['paragraphBorders', ['A', 'B']], ['paragraphBoxes', ['C', 'D']]]);

    // The spaces around the boxes that are drawn stay in the paragraphs beside them
    const before = await convertBody(p(r('A'), GREY + spacing(0, 6)) + p(r('B'), BOX + spacing(8, 4)) + TABLE + p(r('Son')));
    assert.deepEqual(spaces(before).slice(0, 2), [[['A', 0, 0, 12]], ['B', 8, 4, 12]]);
    assert.deepEqual(codes(before), [['paragraphBorders', ['B']], ['paragraphBoxes', ['A']]]);

    const between = await convertBody(TABLE + p(r('A'), BOX) + p(r('B'), GREY) + p(r('C'), BOX) + TABLE + p(r('Son')));
    assert.deepEqual(shape(between), ['hücre', 'A', 'B', 'C', 'hücre', 'Son']);
    assert.deepEqual(codes(between), [['paragraphBorders', ['A', 'C']], ['paragraphBoxes', ['B']]]);
    const alone = await convertBody(TABLE + p(r('A'), BOX) + p(r('B'), BOX) + TABLE + p(r('Son')));
    assert.deepEqual(codes(alone), [['paragraphBorders', ['A', 'B']]]);
    // Two tables never touch
    for (const { doc } of [after, before, between, alone]) {
        assert.ok([...doc.querySelectorAll('elements > table')].every(table => !table.nextElementSibling || table.nextElementSibling.tagName !== 'table'));
    }
});

test('white shading is reported only where it shows: on a filled cell or text box, or a page color', async () => {
    const WHITE = shd('ffffff');
    const cell = (fill, inner) => `<w:tbl><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc>` +
        `<w:tcPr>${fill ? shd(fill) : ''}</w:tcPr>${inner}</w:tc></w:tr></w:tbl>`;
    const box = (fill, inner) => '<w:r><w:drawing><wp:inline><wp:extent cx="2000000" cy="1000000"/><a:graphic>' +
        '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp>' +
        `<wps:spPr><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill></wps:spPr>` +
        `<wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
    const shaded = async (body, options) => (summaries(await convertBody(body, options)).find(([code]) => code === 'paragraphShading') || [null, []])[1];
    const white = text => p(r(text), WHITE);

    assert.deepEqual(await shaded(white('gövde') + cell(null, white('hücre')) + p(r('kutu: ') + box('FFFFFF', white('kutuda')))), []);
    assert.deepEqual(await shaded(cell('D9D9D9', white('gri hücre')) + p('') + cell('FFFFFF', white('beyaz hücre')) + p('') + white('sonra')), ['gri hücre']);
    // The nearest fill is the one behind it
    assert.deepEqual(await shaded(cell('D9D9D9', cell(null, white('içteki')) + p('')) + p('')), ['içteki']);
    assert.deepEqual(await shaded(cell('D9D9D9', cell('FFFFFF', white('içteki')) + p('')) + p('')), []);
    assert.deepEqual(await shaded(p(r('kutu: ') + box('FFFF00', white('sarı kutuda')))), ['sarı kutuda']);
    assert.deepEqual(await shaded(cell('D9D9D9', p(r('kutu: ') + box('FFFFFF', white('kutuda')))) + p('')), []);
    // A white one beside a table keeps its borders' note
    assert.deepEqual(summaries(await convertBody(p(r('Üst'), BOX + WHITE) + TABLE + p(r('Son')))).map(([code]) => code).filter(code => code.startsWith('paragraph')), ['paragraphBorders']);
});

test('white shading in a footnote or endnote is reported only where it shows', async () => {
    const WHITE = shd('FFFFFF');
    const white = text => p(r(text), WHITE);
    const cell = (tcPr, inner, tblPr = '') => `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc>` +
        `<w:tcPr>${tcPr}</w:tcPr>${inner}</w:tc></w:tr></w:tbl>${p('')}`;
    const box = (fill, inner) => p('<w:r><w:drawing><wp:inline><wp:extent cx="2000000" cy="1000000"/><a:graphic>' +
        '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp>' +
        `<wps:spPr><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill></wps:spPr>` +
        `<wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`);
    const tableStyle = inner => `<w:style w:type="table" w:styleId="Dolgu"><w:name w:val="Dolgu"/>${inner}</w:style>`;
    const RED = `<w:tcPr>${shd('FF0000')}</w:tcPr>`;
    const styled = '<w:tblStyle w:val="Dolgu"/>';
    const cases = [
        [white('dipnot'), []],
        [cell('', white('hücre')), []],
        [cell(WHITE, white('hücre')), []],
        [box('FFFFFF', white('kutu')), []],
        [p(r('dipnot'), GREY), ['dipnot']],
        [cell(shd('FF0000'), white('hücre')), ['hücre']],
        [cell(shd('FF0000'), cell('', white('içteki'))), ['içteki']],
        [cell(shd('FF0000'), cell(WHITE, white('içteki'))), []],
        [box('FFFF00', white('kutu')), ['kutu']],
        [cell(shd('FF0000'), box('FFFFFF', white('kutu'))), []],
        [cell('', white('hücre'), styled), ['hücre'], { styles: tableStyle(RED) }],
        [cell(WHITE, white('hücre'), styled), [], { styles: tableStyle(RED) }],
        [cell('', white('başlık'), styled), ['başlık'], { styles: tableStyle(`<w:tblStylePr w:type="firstRow">${RED}</w:tblStylePr>`) }],
        [white('dipnot'), ['dipnot'], { background: '<w:background w:color="FFFF00"/>', settings: '<w:displayBackgroundShape/>' }]
    ];
    for (const [note, expected, options = {}] of cases) {
        for (const type of ['footnote', 'endnote']) {
            const result = await convertBody(p(r('Metin') + `<w:r><w:${type}Reference w:id="1"/></w:r>`), { ...options, [`${type}s`]: { 1: note } });
            const shaded = summaries(result).find(([code]) => code === 'paragraphShading');
            assert.deepEqual(shaded ? shaded[1] : [], expected, `${type}: ${note}`);
        }
    }
});
