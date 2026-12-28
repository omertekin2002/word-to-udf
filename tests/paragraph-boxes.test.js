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
