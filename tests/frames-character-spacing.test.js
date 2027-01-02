const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

// Frames (w:framePr) and character spacing, position and scale (w:spacing, w:position and w:w in a
// w:rPr). Docs.md has no frame, drop cap, letter-spacing, baseline shift or scale attribute, so none is
// written. A drop cap is joined to the paragraph it starts, so its first word reads whole, and is
// reported (dropCaps); a text frame is written in reading order at the margin and reported
// (textFrames); character spacing, position and scale are reported (characterSpacing).

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const style = (type, id, { pPr = '', rPr = '', basedOn = '' } = {}) =>
    `<w:style w:type="${type}" w:styleId="${id}"><w:name w:val="${id}"/>` +
    `${basedOn ? `<w:basedOn w:val="${basedOn}"/>` : ''}${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}</w:style>`;
const docDefaults = rPr => `<w:docDefaults><w:rPrDefault><w:rPr>${rPr}</w:rPr></w:rPrDefault></w:docDefaults>`;
const tbl = cells => '<w:tbl><w:tblGrid>' + cells.map(() => '<w:gridCol w:w="4000"/>').join('') + '</w:tblGrid>' +
    `<w:tr>${cells.map(inner => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`).join('')}</w:tr></w:tbl>`;

// A drop cap's paragraph properties as Word saves them: the frame, and an exact line height the size of the lines it spans
const DROP_CAP = '<w:keepNext/><w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>' +
    '<w:spacing w:after="0" w:line="1449" w:lineRule="exact"/><w:textAlignment w:val="baseline"/>';
const MARGIN_CAP = '<w:framePr w:dropCap="margin" w:lines="2" w:wrap="around" w:vAnchor="text" w:hAnchor="page"/>';
const FRAME = '<w:framePr w:w="3000" w:h="1000" w:wrap="around" w:hAnchor="page" w:x="7000" w:y="1500"/>';
const GREY = '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>';
// The drop cap's letter as Word saves it: a large size, here with its own font, bold and color
const CAP_RUN = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:color w:val="C00000"/><w:position w:val="-10"/>' +
    '<w:kern w:val="0"/><w:sz w:val="80"/>';

// The parser runs in its own realm; copy its values into this one so deepEqual can compare them
const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);
const occurrences = (parsed, code) => (finding(parsed, code) || { occurrences: [] }).occurrences;
const examples = (parsed, code) => occurrences(parsed, code).map(o => o.example);
const codes = parsed => plain(parsed.findings).map(f => f.code);

// The text of each written <paragraph>, in order
const paragraphs = (doc, content) => [...doc.querySelectorAll('elements paragraph')].map(paragraph =>
    [...paragraph.querySelectorAll('content')].map(el => textOf(el, content)).join(''));

// The attributes of the one <content> whose text is text (offsets left out)
const attrs = (doc, content, text) => {
    const all = [...doc.querySelectorAll('content')].filter(el => textOf(el, content) === text);
    assert.equal(all.length, 1, `one <content> for ${text}`);
    return Object.fromEntries([...all[0].attributes]
        .filter(a => !['startOffset', 'length'].includes(a.name)).map(a => [a.name, a.value]));
};

const PLAIN = { family: 'Times New Roman', size: '12' };

test('the issue\'s reproduction: a drop cap D is joined to "avacı vekili olarak", at that paragraph\'s size, and reported', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('D', CAP_RUN), DROP_CAP) + p(r('avacı vekili olarak')) + p(r('Sonraki paragraf')));
    assert.deepEqual(paragraphs(doc, content), ['Davacı vekili olarak', 'Sonraki paragraf']);
    // The letter keeps its font, emphasis and color, but takes the next run's size
    assert.deepEqual(attrs(doc, content, 'D'), { family: 'Arial', size: '12', bold: 'true', foreground: '-4194304' });
    assert.deepEqual(attrs(doc, content, 'avacı vekili olarak'), PLAIN);
    // Word lowers the letter (w:position) and gives its paragraph an exact line height to sit it on the
    // lines it spans; neither is a characterSpacing or lineSpacing note
    assert.deepEqual(findingSummaries(parsed.findings), [
        { code: 'dropCaps', count: 1, examples: ['Davacı vekili olarak'] }
    ]);
    assert.deepEqual(occurrences(parsed, 'dropCaps'),
        [{ example: 'Davacı vekili olarak', location: { kind: 'paragraph', paragraph: 1 } }]);
});

test('the drop cap takes the size of the following paragraph\'s first text, and the paragraph keeps its own properties', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('B', CAP_RUN), DROP_CAP + '<w:jc w:val="center"/>') +
        p(r('üyük', '<w:sz w:val="28"/>') + r(' harf'), '<w:jc w:val="both"/>'));
    assert.deepEqual(paragraphs(doc, content), ['Büyük harf']);
    assert.equal(attrs(doc, content, 'B').size, '14');
    assert.equal(doc.querySelector('elements paragraph').getAttribute('Alignment'), '3');
    assert.equal(plain(parsed.elements).length, 1);
});

test('a margin drop cap and a drop cap through a paragraph style are joined too', async () => {
    const styles = style('paragraph', 'Cap', { pPr: DROP_CAP }) + style('paragraph', 'Cap2', { basedOn: 'Cap' });
    const { doc, content, parsed } = await convertBody(
        p(r('K', CAP_RUN), MARGIN_CAP) + p(r('arar')) +
        p(r('M', CAP_RUN), '<w:pStyle w:val="Cap2"/>') + p(r('ahkeme')),
        { styles });
    assert.deepEqual(paragraphs(doc, content), ['Karar', 'Mahkeme']);
    assert.deepEqual(occurrences(parsed, 'dropCaps'), [
        { example: 'Karar', location: { kind: 'paragraph', paragraph: 1 } },
        { example: 'Mahkeme', location: { kind: 'paragraph', paragraph: 2 } }
    ]);
});

test('a paragraph\'s own w:framePr without a drop cap turns off a drop cap from its style, and dropCap="none" is a frame', async () => {
    const styles = style('paragraph', 'Cap', { pPr: '<w:framePr w:dropCap="drop" w:lines="3" w:wrap="around"/>' });
    const { doc, content, parsed } = await convertBody(
        p(r('Kutu'), '<w:pStyle w:val="Cap"/><w:framePr w:dropCap="none" w:w="2000" w:wrap="around"/>') + p(r('Metin')),
        { styles });
    assert.deepEqual(paragraphs(doc, content), ['Kutu', 'Metin']);
    assert.deepEqual(codes(parsed), ['textFrames']);
});

test('a drop cap with no paragraph after it in its container stays its own paragraph and is still reported', async () => {
    // The end of the body
    const last = await convertBody(p(r('Önce')) + p(r('S', CAP_RUN), DROP_CAP));
    assert.deepEqual(paragraphs(last.doc, last.content), ['Önce', 'S']);
    assert.equal(attrs(last.doc, last.content, 'S').size, '40');
    assert.deepEqual(occurrences(last.parsed, 'dropCaps'), [{ example: 'S', location: { kind: 'paragraph', paragraph: 2 } }]);
    assert.deepEqual(codes(last.parsed), ['dropCaps']);

    // A table follows
    const table = await convertBody(p(r('T', CAP_RUN), DROP_CAP) + tbl([p(r('hücre'))]) + p(r('sonra')));
    assert.deepEqual(paragraphs(table.doc, table.content), ['T', 'hücre', 'sonra']);
    assert.deepEqual(occurrences(table.parsed, 'dropCaps'), [{ example: 'T', location: { kind: 'paragraph', paragraph: 1 } }]);

    // The last paragraph of a cell: the paragraph after the table is in another container
    const cell = await convertBody(tbl([p(r('ilk')) + p(r('H', CAP_RUN), DROP_CAP)]) + p(r('ücre dışı')));
    assert.deepEqual(paragraphs(cell.doc, cell.content), ['ilk', 'H', 'ücre dışı']);
    assert.deepEqual(occurrences(cell.parsed, 'dropCaps'), [{ example: 'H', location: { kind: 'cell', table: 1, row: 1, cell: 1 } }]);

    // A drop cap that ends a section isn't joined across the section break
    const section = await convertBody(p(r('B', CAP_RUN), DROP_CAP + '<w:sectPr/>') + p(r('ölüm')));
    assert.deepEqual(paragraphs(section.doc, section.content), ['B', 'ölüm']);
    assert.deepEqual(examples(section.parsed, 'dropCaps'), ['B']);
});

test('a bookmark or comment range between a drop cap and its paragraph doesn\'t keep them apart', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('D', CAP_RUN), DROP_CAP) +
        '<w:bookmarkStart w:id="0" w:name="_GoBack"/><w:bookmarkEnd w:id="0"/><w:commentRangeStart w:id="1"/>' +
        p(r('avacı vekili')) + p(r('Sonraki')));
    assert.deepEqual(paragraphs(doc, content), ['Davacı vekili', 'Sonraki']);
    assert.equal(attrs(doc, content, 'D').size, '12');
    assert.deepEqual(occurrences(parsed, 'dropCaps'),
        [{ example: 'Davacı vekili', location: { kind: 'paragraph', paragraph: 1 } }]);

    // Past the bookmark the same things still keep them apart
    const table = await convertBody(p(r('T', CAP_RUN), DROP_CAP) + '<w:bookmarkStart w:id="0" w:name="a"/>' + tbl([p(r('hücre'))]));
    assert.deepEqual(paragraphs(table.doc, table.content).slice(0, 2), ['T', 'hücre']);
});

test('a frame with only a page break after a drop cap is passed over', async () => {
    const FRAMED = '<w:framePr w:w="2000" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>';
    const pageBreak = pPr => p('<w:r><w:br w:type="page"/></w:r>', pPr);
    const box = content => '<w:r><w:pict><v:shape style="width:144pt;height:200pt"><v:textbox>' +
        `<w:txbxContent>${content}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
    const cap = p(r('Z', CAP_RUN), DROP_CAP);
    for (const [name, xml, expected] of [
        ['frame', cap + pageBreak(FRAMED) + p(r('eytin')) + p(r('Son')), ['Zeytin', 'Son']],
        ['two frames', cap + pageBreak(FRAMED) + pageBreak(FRAMED) + p(r('eytin')) + p(r('Son')), ['Zeytin', 'Son']],
        ['a second drop cap', cap + pageBreak(DROP_CAP) + p(r('eytin')) + p(r('Son')), ['Zeytin', 'Son']],
        ['in a text box', p(r('Dış') + box(cap + pageBreak('') + p(r('eytin')))) + p(r('Son')), ['Dış', 'Zeytin', 'Son']],
        ['at the end', p(r('İlk')) + cap + pageBreak(FRAMED), ['İlk', 'Z']],
        ['before a table', cap + pageBreak(FRAMED) + tbl([p(r('hücre'))]) + p(r('Son')), ['Z', 'hücre', 'Son']],
        ['that ends a section', cap + pageBreak(FRAMED + '<w:sectPr/>') + p(r('eytin')) + p(r('Son')), ['Z', 'eytin', 'Son']]
    ]) {
        const { doc, content, parsed } = await convertBody(xml);
        assert.deepEqual(paragraphs(doc, content).filter(text => text.trim() !== ''), expected, name);
        assert.equal(plain(parsed.findings).find(({ code }) => code === 'dropCaps').count, 1, name);
        assert.equal(plain(parsed.elements).filter(({ type }) => type === 'pageBreak').length, name === 'that ends a section' ? 1 : 0, name);
    }

    // The text box anchored in the frame that is passed over is kept
    const boxed = await convertBody(cap + p('<w:r><w:br w:type="page"/></w:r>' + box(p(r('Kutu'))), FRAMED) + p(r('eytin')));
    assert.deepEqual(paragraphs(boxed.doc, boxed.content), ['Zeytin', 'Kutu']);

    // It still counts where a later note says where it is
    const after = await convertBody(cap + pageBreak(FRAMED) + p(r('eytin')) + p(r('S', CAP_RUN), DROP_CAP) + p(r('on')));
    assert.deepEqual(occurrences(after.parsed, 'dropCaps').map(({ location }) => location.paragraph), [1, 3]);

    // A page break in an ordinary paragraph ends the page
    const ordinary = await convertBody(cap + pageBreak('') + p(r('eytin')));
    assert.match(ordinary.xml, /<page-break \/>/);
});

test('a drop cap inside a table cell joins the next paragraph in that cell', async () => {
    const { doc, content, parsed } = await convertBody(
        tbl([p(r('D', CAP_RUN), DROP_CAP) + p(r('elil listesi')), p(r('ikinci hücre'))]));
    assert.deepEqual(paragraphs(doc, content), ['Delil listesi', 'ikinci hücre']);
    assert.equal(attrs(doc, content, 'D').size, '12');
    assert.deepEqual(occurrences(parsed, 'dropCaps'),
        [{ example: 'Delil listesi', location: { kind: 'cell', table: 1, row: 1, cell: 1 } }]);
});

test('a joined drop cap starts a new page when the paragraph after it has Page break before', async () => {
    const styles = style('paragraph', 'NewPage', { pPr: '<w:pageBreakBefore/>' });
    for (const [pPr, options] of [['<w:pageBreakBefore/>', {}], ['<w:pStyle w:val="NewPage"/>', { styles }]]) {
        const { doc, content, parsed } = await convertBody(
            p(r('Önceki sayfa')) + p(r('D', CAP_RUN), DROP_CAP) + p(r('avacı'), pPr), options);
        assert.deepEqual(paragraphs(doc, content), ['Önceki sayfa', 'Davacı']);
        assert.deepEqual(plain(parsed.elements).map(element => element.type), ['paragraph', 'pageBreak', 'paragraph']);
        assert.equal(doc.querySelectorAll('elements page-break').length, 1);
    }
    // On the drop cap itself, as Word applies it to the frame's paragraph
    const own = await convertBody(p(r('Önceki sayfa')) + p(r('D', CAP_RUN), DROP_CAP + '<w:pageBreakBefore/>') + p(r('avacı')));
    assert.deepEqual(plain(own.parsed.elements).map(element => element.type), ['paragraph', 'pageBreak', 'paragraph']);
});

test('later findings count the joined paragraph once, so they point at the right paragraph', async () => {
    const { parsed } = await convertBody(
        p(r('D', CAP_RUN), DROP_CAP) + p(r('avacı')) + p(r('Gri'), GREY) + tbl([p(r('Gri hücre'), GREY)]) + p(r('Son'), GREY) + p(r('Düz')) + p(r('Kutu'), GREY));
    // The paragraphs beside the table are reported once the body's boxes are written
    assert.deepEqual(occurrences(parsed, 'paragraphShading'), [
        { example: 'Gri hücre', location: { kind: 'cell', table: 1, row: 1, cell: 1 } },
        { example: 'Gri', location: { kind: 'paragraph', paragraph: 2 } },
        { example: 'Son', location: { kind: 'paragraph', paragraph: 3 } }
    ]);
    assert.deepEqual(occurrences(parsed, 'paragraphBoxes'), [{ example: 'Kutu', location: { kind: 'paragraph', paragraph: 5 } }]);
});

test('a positioned frame gives one textFrames note and is written exactly as without the frame', async () => {
    const body = framePr => p(r('Esas No: 2026/123'), framePr) + p(r('Davacı vekili olarak'));
    const framed = await convertBody(body(FRAME));
    const unframed = await convertBody(body(''));
    assert.equal(framed.xml, unframed.xml);
    assert.deepEqual(findingSummaries(framed.parsed.findings), [
        { code: 'textFrames', count: 1, examples: ['Esas No: 2026/123'] }
    ]);
    assert.deepEqual(occurrences(framed.parsed, 'textFrames'),
        [{ example: 'Esas No: 2026/123', location: { kind: 'paragraph', paragraph: 1 } }]);
    assert.equal(finding(unframed.parsed, 'textFrames'), undefined);

    // Through a paragraph style, and in a table cell
    const styled = await convertBody(p(r('Kaşe'), '<w:pStyle w:val="Box"/>') + tbl([p(r('Hücre kutusu'), FRAME)]),
        { styles: style('paragraph', 'Box', { pPr: FRAME }) });
    assert.deepEqual(occurrences(styled.parsed, 'textFrames'), [
        { example: 'Kaşe', location: { kind: 'paragraph', paragraph: 1 } },
        { example: 'Hücre kutusu', location: { kind: 'cell', table: 1, row: 1, cell: 1 } }
    ]);
});

test('character spacing, position and scale each give one characterSpacing note per paragraph, and write nothing new', async () => {
    const reported = [['<w:spacing w:val="60"/>', 'D A V A C I'], ['<w:spacing w:val="-20"/>', 'sıkışık'],
        ['<w:position w:val="6"/>', 'yükseltilmiş'], ['<w:position w:val="-4"/>', 'alçaltılmış'], ['<w:w w:val="150"/>', 'geniş']];
    const { doc, content, parsed } = await convertBody(reported.map(([rPr, text]) => p(r(text, rPr))).join('') +
        p(r('iki', '<w:spacing w:val="40"/>') + r(' run', '<w:w w:val="80"/>')));
    assert.deepEqual(findingSummaries(parsed.findings), [
        { code: 'characterSpacing', count: 6, examples: ['D A V A C I', 'sıkışık', 'yükseltilmiş'] }
    ]);
    assert.deepEqual(occurrences(parsed, 'characterSpacing').map(o => o.location.paragraph), [1, 2, 3, 4, 5]);
    for (const [, text] of reported) assert.deepEqual(attrs(doc, content, text), PLAIN, text);
    for (const paragraph of plain(parsed.elements)) {
        for (const run of paragraph.runs) {
            for (const key of ['letterSpacing', 'baselineShift', 'textScale']) assert.equal(key in run, false, key);
        }
    }
});

test('character spacing, position and scale are reported through a character style, a paragraph style and the document defaults', async () => {
    const styles = style('character', 'Spaced', { rPr: '<w:spacing w:val="60"/>' }) +
        style('character', 'Raised', { basedOn: 'Spaced', rPr: '<w:spacing w:val="0"/><w:position w:val="6"/>' }) +
        style('paragraph', 'Wide', { rPr: '<w:w w:val="150"/>' });
    const { parsed } = await convertBody(
        p(r('karakter stili', '<w:rStyle w:val="Spaced"/>')) +
        p(r('zincir', '<w:rStyle w:val="Raised"/>')) +
        p(r('paragraf stili'), '<w:pStyle w:val="Wide"/>'),
        { styles });
    assert.deepEqual(examples(parsed, 'characterSpacing'), ['karakter stili', 'zincir', 'paragraf stili']);

    const defaults = await convertBody(p(r('varsayılan')), { styles: docDefaults('<w:position w:val="-4"/>') });
    assert.deepEqual(examples(defaults.parsed, 'characterSpacing'), ['varsayılan']);
});

test('Title\'s half-point condensing, zero values, 100% scale and kerning give no note, and a later 0 or 100 turns an inherited value off', async () => {
    const styles = style('paragraph', 'Title', { rPr: '<w:spacing w:val="-10"/><w:kern w:val="28"/>' }) +
        style('paragraph', 'Spaced', { rPr: '<w:spacing w:val="60"/><w:position w:val="6"/><w:w w:val="150"/>' }) +
        style('character', 'Plain', { rPr: '<w:spacing w:val="0"/><w:position w:val="0"/><w:w w:val="100"/>' });
    const { parsed } = await convertBody(
        p(r('BAŞLIK'), '<w:pStyle w:val="Title"/>') +
        p(r('sıfır', '<w:spacing w:val="0"/><w:position w:val="0"/><w:w w:val="100"/>')) +
        p(r('yarım', '<w:spacing w:val="-19"/><w:kern w:val="16"/>')) +
        p(r('doğrudan kapalı', '<w:spacing w:val="0"/><w:position w:val="0"/><w:w w:val="100"/>'), '<w:pStyle w:val="Spaced"/>') +
        p(r('stil kapalı', '<w:rStyle w:val="Plain"/>'), '<w:pStyle w:val="Spaced"/>'),
        { styles: docDefaults('<w:spacing w:val="60"/>') + styles });
    // Each paragraph's style or run sets a value of its own over the document defaults' 3 pt
    assert.equal(finding(parsed, 'characterSpacing'), undefined);
});

test('hidden and whitespace-only runs with character spacing don\'t count', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('görünür') + r('gizli', '<w:vanish/><w:spacing w:val="60"/>') + r('   ', '<w:spacing w:val="60"/>') +
            r('x', '<w:vanish/><w:w w:val="200"/>')));
    assert.equal(finding(parsed, 'characterSpacing'), undefined);
    assert.deepEqual(codes(parsed), ['hiddenText']);
    assert.match(paragraphs(doc, content)[0], /^görünür/);
});

test('text under the bottom of a frame with an exact height, which Word doesn\'t show, is reported as clippedText and not quoted', async () => {
    const frame = (height, rule = 'exact', y = 1500) => `<w:framePr w:w="3000" w:h="${height}"${rule ? ` w:hRule="${rule}"` : ''} w:wrap="around" w:hAnchor="page" w:x="7000" w:y="${y}"/>`;
    const convert = async (body, options) => {
        const { parsed, content } = await convertBody(body + p(r('Metin')), options);
        assert.ok(content.includes('Dosya notu'));
        return [occurrences(parsed, 'clippedText').map(({ example, location }) => [example, location.paragraph || location.kind]), examples(parsed, 'textFrames').filter(Boolean), (finding(parsed, 'textFrames') || {}).count];
    };
    const two = pPr => p(r('Kaşe'), pPr) + p(r('Dosya notu'), pPr);

    // A line high: the second paragraph of the frame is cut off
    assert.deepEqual(await convert(two(frame(300))), [[['', 1]], [], 2]);
    assert.deepEqual(await convert(two('<w:pStyle w:val="Box"/>'), { styles: style('paragraph', 'Box', { pPr: frame(300) }) }), [[['', 1]], [], 2]);
    // A bookmark between them doesn't part the frame
    assert.deepEqual(await convert(p(r('Kaşe'), frame(300)) + '<w:bookmarkStart w:id="1" w:name="a"/>' + p(r('Dosya notu'), frame(300))), [[['', 1]], [], 2]);
    // One that has room or grows, and two frames of one line each
    for (const body of [two(frame(900)), two(frame(300, 'atLeast')), two(frame(300, '')), p(r('Kaşe'), frame(300)) + p(r('Dosya notu'), frame(300, 'exact', 3000)),
        p(r('Kaşe'), frame(300)) + p(r('Arada')) + p(r('Dosya notu'), frame(300))]) {
        assert.deepEqual(await convert(body), [[], ['Kaşe', 'Dosya notu'], 2], body);
    }
    // In a table cell
    const cell = await convertBody(tbl([two(frame(300))]));
    assert.deepEqual(occurrences(cell.parsed, 'clippedText'), [{ example: '', location: { kind: 'cell', table: 1, row: 1, cell: 1 } }]);
    // A drop cap has an exact height too
    const cap = '<w:framePr w:dropCap="drop" w:lines="3" w:h="300" w:hRule="exact" w:wrap="around"/>';
    assert.deepEqual(codes((await convertBody(p(r('D', '<w:sz w:val="80"/>'), cap) + p(r('avacı')))).parsed), ['dropCaps']);
});
