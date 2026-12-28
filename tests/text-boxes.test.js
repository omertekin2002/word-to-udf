const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, findingSummaries, assertTextInOrder } = require('./helpers');
const { loadPage } = require('./helpers/page');

// A text box (Insert › Text Box, or a shape with text) is a story of its own that Word places on the
// page. Its paragraphs are written after the paragraph it is anchored in, at the margin and full
// width, so each one that shows something is a textBoxes note there.

const p = inner => `<w:p>${inner}</w:p>`;
const r = text => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const tbl = rows => '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
    rows.map(cells => `<w:tr>${cells.map(inner => `<w:tc>${inner}</w:tc>`).join('')}</w:tr>`).join('') + '</w:tbl>';

const SHAPE_URI = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const shape = content => `<a:graphic><a:graphicData uri="${SHAPE_URI}"><wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr>` +
    `<wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>`;
/** A DrawingML text box anchored to the page, at the top right */
const anchoredBox = content => '<w:drawing><wp:anchor simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:simplePos x="0" y="0"/>' +
    '<wp:positionH relativeFrom="page"><wp:posOffset>5029200</wp:posOffset></wp:positionH>' +
    '<wp:positionV relativeFrom="page"><wp:posOffset>457200</wp:posOffset></wp:positionV>' +
    `<wp:extent cx="1828800" cy="457200"/><wp:wrapSquare wrapText="bothSides"/>${shape(content)}</wp:anchor></w:drawing>`;
const inlineBox = content => `<w:drawing><wp:inline><wp:extent cx="1828800" cy="457200"/>${shape(content)}</wp:inline></w:drawing>`;
const vmlBox = content => '<w:pict><v:shape style="position:absolute;margin-left:300pt;margin-top:10pt;width:144pt;height:36pt">' +
    `<v:textbox><w:txbxContent>${content}</w:txbxContent></v:textbox></v:shape></w:pict>`;
const run = inner => `<w:r>${inner}</w:r>`;
/** What Word saves: the DrawingML text box, with the same text box in VML as the fallback */
const alternateBox = content => run('<mc:AlternateContent><mc:Choice Requires="wps">' + anchoredBox(content) + '</mc:Choice>' +
    `<mc:Fallback>${vmlBox(content)}</mc:Fallback></mc:AlternateContent>`);

const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);
const occurrences = (parsed, code) => (finding(parsed, code) || { occurrences: [] }).occurrences;
const codes = parsed => plain(parsed.findings).map(f => f.code);

const HEADING = 'ANKARA 3. ASLİYE HUKUK MAHKEMESİ';
const STAMP = 'TEDBİR TALEPLİDİR';

test('an anchored text box with a VML fallback gives one textBoxes note at its anchor paragraph, and is written as before', async () => {
    const boxed = await convertBody(p(r(HEADING) + alternateBox(p(r(STAMP)))) + p(r('DAVACI: Ali Veli')));
    assert.deepEqual(findingSummaries(boxed.parsed.findings), [{ code: 'textBoxes', count: 1, examples: [STAMP] }]);
    assert.deepEqual(occurrences(boxed.parsed, 'textBoxes'), [{ example: STAMP, location: { kind: 'paragraph', paragraph: 1 } }]);

    // The box's paragraph is written right after the heading, as an ordinary paragraph would be
    assertTextInOrder(boxed.content, [HEADING, STAMP, 'DAVACI: Ali Veli']);
    const ordinary = await convertBody(p(r(HEADING)) + p(r(STAMP)) + p(r('DAVACI: Ali Veli')));
    assert.equal(boxed.content, ordinary.content);
    assert.equal(boxed.doc.querySelectorAll('elements > paragraph').length, 3);
});

test('an inline, a VML-only and a DrawingML-only text box each give exactly one note', async () => {
    for (const [name, box] of [
        ['inline', run(inlineBox(p(r(STAMP))))],
        ['VML', run(vmlBox(p(r(STAMP))))],
        ['anchored', run(anchoredBox(p(r(STAMP))))]
    ]) {
        const { content, parsed } = await convertBody(p(r(HEADING) + box));
        assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'textBoxes', count: 1, examples: [STAMP] }], name);
        assertTextInOrder(content, [HEADING, STAMP]);
    }
});

test('two text boxes in one paragraph count 2; a text box in a table cell is located at that cell', async () => {
    const two = await convertBody(p(r(HEADING) + alternateBox(p(r(STAMP))) + run(anchoredBox(p(r('İVEDİDİR'))))));
    assert.deepEqual(findingSummaries(two.parsed.findings), [{ code: 'textBoxes', count: 2, examples: [STAMP, 'İVEDİDİR'] }]);
    assert.deepEqual(occurrences(two.parsed, 'textBoxes').map(o => o.location), [
        { kind: 'paragraph', paragraph: 1 }, { kind: 'paragraph', paragraph: 1 }
    ]);

    const cell = await convertBody(p(r('Giriş')) + tbl([[p(r('Sol')), p(r('Sağ') + alternateBox(p(r('Dosya No: 2026/1'))))]]));
    assert.deepEqual(findingSummaries(cell.parsed.findings), [{ code: 'textBoxes', count: 1, examples: ['Dosya No: 2026/1'] }]);
    assert.deepEqual(occurrences(cell.parsed, 'textBoxes'),
        [{ example: 'Dosya No: 2026/1', location: { kind: 'cell', table: 1, row: 1, cell: 2 } }]);
});

test('a text box whose text is all hidden, deleted or empty gives no note', async () => {
    const hidden = '<w:r><w:rPr><w:vanish/></w:rPr><w:t>Gizli kaşe</w:t></w:r>';
    const deleted = '<w:del w:id="1" w:author="Yazar" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>Silinen kaşe</w:delText></w:r></w:del>';
    for (const [name, content] of [
        ['hidden', p(hidden)],
        ['deleted', p(deleted)],
        ['empty', p('')],
        ['whitespace', p(r('   '))],
        ['no paragraphs', '']
    ]) {
        const { parsed } = await convertBody(p(r(HEADING) + alternateBox(content)));
        assert.ok(!codes(parsed).includes('textBoxes'), `${name}: ${JSON.stringify(plain(parsed.findings))}`);
    }
});

test('a text box in the header is written after the paragraph anchoring it, once, and reported there', async () => {
    const { content, parsed } = await convertBody(p(r('Gövde')), {
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p(r('Büro') + alternateBox(p(r(STAMP)))) }]
    });
    assert.equal(content, `Büro${STAMP}Gövde`);
    assert.deepEqual(plain(parsed.findings), [{ code: 'textBoxes', count: 1, examples: [STAMP],
        occurrences: [{ example: STAMP, location: { kind: 'header' } }] }]);
});

test('a text box nested in another is reported on its own, and the outer one only when it shows text of its own', async () => {
    const inner = run(anchoredBox(p(r('İç kutu'))));
    const both = await convertBody(p(r(HEADING) + run(anchoredBox(p(r('Dış kutu') + inner)))));
    assert.deepEqual(findingSummaries(both.parsed.findings), [{ code: 'textBoxes', count: 2, examples: ['İç kutu', 'Dış kutu'] }]);
    assert.deepEqual(occurrences(both.parsed, 'textBoxes').map(o => o.location), [
        { kind: 'paragraph', paragraph: 1 }, { kind: 'paragraph', paragraph: 1 }
    ]);
    assertTextInOrder(both.content, [HEADING, 'Dış kutu', 'İç kutu']);

    // An outer box that only holds the inner one shows nothing of its own
    const onlyInner = await convertBody(p(r(HEADING) + run(anchoredBox(p(inner)))));
    assert.deepEqual(findingSummaries(onlyInner.parsed.findings), [{ code: 'textBoxes', count: 1, examples: ['İç kutu'] }]);
});

const pageBreak = '<w:r><w:br w:type="page"/></w:r>';
/** The body's elements in order: each paragraph's text, and '=' for a page break */
const flow = ({ doc, content }) => [...doc.querySelector('elements').children].map(el => el.localName === 'page-break' ? '='
    : [...el.querySelectorAll('[startOffset]')].map(part => content.substr(+part.getAttribute('startOffset'), +part.getAttribute('length'))).join(''));

test('a text box anchored before a page break in its paragraph is written on the page of its anchor', async () => {
    const box = alternateBox(p(r('Kapak')) + p(r('Kılavuz')));
    const last = alternateBox(p(r('Son kutu')));
    for (const [name, body, expected] of [
        ['only the break after it', p(box + pageBreak), ['Kapak', 'Kılavuz', '=', 'Bölüm']],
        ['VML', p(run(vmlBox(p(r('Kapak')))) + pageBreak), ['Kapak', '=', 'Bölüm']],
        ['in one run', p(`<w:r>${anchoredBox(p(r('Kapak')))}<w:br w:type="page"/></w:r>`), ['Kapak', '=', 'Bölüm']],
        ['text on both sides', p(r('Önce ') + box + r('sonra') + pageBreak + r('yeni sayfa')), ['Önce sonra', 'Kapak', 'Kılavuz', '=', 'yeni sayfa', 'Bölüm']],
        ['a box on each page', p(r('Bir') + box + pageBreak + r('iki') + last), ['Bir', 'Kapak', 'Kılavuz', '=', 'iki', 'Son kutu', 'Bölüm']],
        ['between two breaks', p(r('Bir') + pageBreak + box + pageBreak + r('iki')), ['Bir', '=', 'Kapak', 'Kılavuz', '=', 'iki', 'Bölüm']],
        ['after the break', p(pageBreak + box), ['=', 'Kapak', 'Kılavuz', 'Bölüm']],
        ['a column break, which ends the page', p(box + '<w:r><w:br w:type="column"/></w:r>'), ['Kapak', 'Kılavuz', '=', 'Bölüm']],
        ['only where Word last broke the page', p(r('Bir') + box + '<w:r><w:lastRenderedPageBreak/></w:r>' + r(' iki')), ['Bir iki', 'Kapak', 'Kılavuz', 'Bölüm']]
    ]) {
        const converted = await convertBody(body + p(r('Bölüm')));
        assert.deepEqual(flow(converted), expected, name);
        assert.deepEqual([...new Set(occurrences(converted.parsed, 'textBoxes').map(o => o.location.paragraph))], [1], name);
    }
    // Joined to the next paragraph over a hidden mark
    const joined = await convertBody('<w:p><w:pPr><w:rPr><w:vanish/><w:specVanish/></w:rPr></w:pPr>' + r('Bir ') + box + '</w:p>' +
        p(r('iki') + pageBreak + r('üç')) + p(r('Bölüm')));
    assert.deepEqual(flow(joined), ['Bir iki', 'Kapak', 'Kılavuz', '=', 'üç', 'Bölüm']);
});

test('a numbered paragraph cut at a page break behind its text box keeps one number', async () => {
    const numbering = '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>' +
        '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>';
    const item = inner => `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${inner}</w:p>`;
    const box = alternateBox(p(r('Kutu')));
    const converted = await convertBody(item(r('Bir') + box + pageBreak + r('devamı')) + item(r('İki')) + item(box + pageBreak + r('Üç')), { numbering });
    assert.deepEqual(flow(converted), ['Bir', 'Kutu', '=', 'devamı', 'İki', 'Kutu', '=', 'Üç']);
    assert.deepEqual([...converted.doc.querySelectorAll('elements > paragraph')].map(el => el.hasAttribute('ListId')),
        [true, false, false, true, false, true]);
});

test('a page break in a text box or frame of the body is a line break between its words, and ends no page', async () => {
    const framed = inner => `<w:p><w:pPr><w:framePr w:w="3000" w:hAnchor="page" w:x="1000" w:y="2000"/></w:pPr>${inner}</w:p>`;
    for (const [name, body, expected] of [
        ['DrawingML', p(r('Çapa') + run(anchoredBox(p(r('iki') + pageBreak + r('üç'))))), ['Çapa', 'iki\nüç', 'Bölüm']],
        ['VML', p(r('Çapa') + run(vmlBox(p(r('iki') + pageBreak + r('üç'))))), ['Çapa', 'iki\nüç', 'Bölüm']],
        ['frame', framed(r('iki') + pageBreak + r('üç')), ['iki\nüç', 'Bölüm']],
        ['last in the box', p(r('Çapa') + run(anchoredBox(p(r('iki') + pageBreak)))), ['Çapa', 'iki', 'Bölüm']],
        ['alone in the box', p(r('Çapa') + run(anchoredBox(p(r('iki')) + p(pageBreak)))), ['Çapa', 'iki', 'Bölüm']]
    ]) {
        assert.deepEqual(flow(await convertBody(body + p(r('Bölüm')))), expected, name);
    }
});

/** A text box of the given size in points, floating beside the line, with the given wps:bodyPr */
const sizedBox = (content, { width = 150, height = 24, body = '<wps:bodyPr><a:noAutofit/></wps:bodyPr>', xfrm = '', txbx = '' } = {}) =>
    '<w:r><w:drawing><wp:anchor simplePos="0" relativeHeight="5" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
    `<wp:extent cx="${width * 12700}" cy="${height * 12700}"/><wp:wrapSquare wrapText="bothSides"/><a:graphic><a:graphicData uri="${SHAPE_URI}">` +
    `<wps:wsp><wps:spPr>${xfrm}<a:prstGeom prst="rect"/></wps:spPr><wps:txbx${txbx}><w:txbxContent>${content}</w:txbxContent></wps:txbx>${body}</wps:wsp>` +
    '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
const sizedVml = (content, { width = 150, height = 24, style = '', boxStyle = '', inset = '' } = {}) =>
    `<w:r><w:pict><v:rect style="position:absolute;width:${width}pt;height:${height}pt;${style}"><v:textbox style="${boxStyle}"${inset}>` +
    `<w:txbxContent>${content}</w:txbxContent></v:textbox></v:rect></w:pict></w:r>`;

test('a text box of a fixed size whose text goes on below its edge is reported, its text kept and not quoted', async () => {
    const lines = p(r('GÖRÜNEN SATIR')) + p(r('YARIM SATIR')) + p(r('SIĞMAYAN SATIR'));
    const long = p(r('Davacı vekili olarak duruşma gününün taraflara bildirilmesini talep ederiz. '.repeat(3)));
    for (const [name, box] of [
        ['paragraphs', sizedBox(lines)],
        ['no autofit element', sizedBox(lines, { body: '<wps:bodyPr/>' })],
        ['a wrapped line', sizedBox(long, { height: 40 })],
        ['a tick box', sizedBox(lines, { width: 15, height: 14 })],
        ['VML', sizedVml(lines)],
        ['a table in it', sizedBox(tbl([[p(r('Bir')), p(r('İki'))], [p(r('Üç')), p(r('Dört'))], [p(r('Beş')), p(r('Altı'))]]) + p(''))]
    ]) {
        const { content, parsed } = await convertBody(p(r(HEADING) + box));
        assert.deepEqual(finding(parsed, 'clippedText'), { code: 'clippedText', count: 1, examples: [],
            occurrences: [{ example: '', location: { kind: 'paragraph', paragraph: 1 } }] }, name);
        if (box.includes(lines)) assertTextInOrder(content, [HEADING, 'GÖRÜNEN SATIR', 'YARIM SATIR', 'SIĞMAYAN SATIR']);
    }
});

test('a text box with room, one that grows, and one whose lines can\'t be placed give no clippedText note', async () => {
    const lines = p(r('Birinci satır')) + p(r('İkinci satır')) + p(r('Üçüncü satır'));
    const bodyPr = (inner, attributes = '') => ({ body: `<wps:bodyPr${attributes}>${inner}</wps:bodyPr>` });
    const exact = text => `<w:p><w:pPr><w:spacing w:line="160" w:lineRule="exact"/></w:pPr>${r(text)}</w:p>`;
    for (const [name, box] of [
        ['room', sizedBox(lines, { height: 50 })],
        ['one line in a low box', sizedBox(p(r('Tek satır')), { height: 8 })],
        ['empty paragraphs at the end', sizedBox(p(r('Tek satır')) + p('') + p('') + p(r('  ')))],
        ['grows', sizedBox(lines, bodyPr('<a:spAutoFit/>'))],
        ['shrinks its text', sizedBox(lines, bodyPr('<a:normAutofit fontScale="50000"/>'))],
        ['turned text', sizedBox(lines, bodyPr('', ' vert="vert270"'))],
        ['a turned box', sizedBox(lines, { xfrm: '<a:xfrm rot="5400000"/>' })],
        ['no wrapping', sizedBox(p(r('Davacı vekili olarak talep ederiz. '.repeat(4))), bodyPr('', ' wrap="none"'))],
        ['goes on in another box', sizedBox(lines, { txbx: ' id="4"' }) +
            run(anchoredBox('').replace(/<wps:txbx>.*<\/wps:txbx>/, '<wps:linkedTxbx id="4" seq="1"/>'))],
        ['lines set exactly', sizedBox(exact('Birinci satır') + exact('İkinci satır') + exact('Üçüncü satır'), { height: 30 })],
        ['VML that grows', sizedVml(lines, { boxStyle: 'mso-fit-shape-to-text:t' })],
        ['VML of a share of the page', sizedVml(lines, { style: 'mso-height-percent:200' })],
        ['VML with room', sizedVml(lines, { height: 45, inset: ' inset="0,0,0,0"' })],
        ['VML turned text', sizedVml(lines, { boxStyle: 'layout-flow:vertical' })],
        ['VML without a height', sizedVml(lines).replace('height:24pt;', '')]
    ]) {
        const { parsed } = await convertBody(p(r(HEADING) + box));
        assert.ok(!codes(parsed).includes('clippedText'), name);
    }
});

test('textBoxes has a layout tier, a message in both languages, and is listed in the receipt', async () => {
    const { run: runPage, strings } = await loadPage({ app: true });
    assert.equal(runPage('FINDING_TIERS').textBoxes, 'layout');
    assert.equal(runPage('FINDING_KEYS').textBoxes, 'notes.textBoxes');
    assert.ok(runPage('QUOTED_EXAMPLE_CODES').includes('textBoxes'));
    assert.match(strings.tr['notes.textBoxes'], /metin kutu/i);
    assert.match(strings.en['notes.textBoxes'], /text box/i);

    const lines = runPage('buildReceipt')({
        source: { name: 'dilekçe.docx', size: '1 KB', lastModified: null, output: 'dilekçe.udf' },
        convertedAt: Date.UTC(2026, 11, 5, 12), sourceHash: 'a'.repeat(64), outputHash: 'b'.repeat(64),
        findings: [{ code: 'textBoxes', count: 1, examples: [STAMP],
            occurrences: [{ example: STAMP, location: { kind: 'paragraph', paragraph: 1 } }] }]
    }).split('\r\n');
    const at = lines.indexOf(`* ${strings.tr['notes.textBoxes']}`);
    assert.ok(at > lines.indexOf('Yapı ve düzen değişti'), lines.join('\n'));
    assert.ok(lines.slice(at).some(line => line.includes(`“${STAMP}”`)), lines.join('\n'));
});

test('the footnote note no longer says footnotes lose their formatting, and still says where they went', async () => {
    const { strings } = await loadPage();
    assert.doesNotMatch(strings.tr['notes.notesMoved'], /biçimlendirme olmadan/);
    assert.doesNotMatch(strings.en['notes.notesMoved'], /without formatting/);
    assert.match(strings.tr['notes.notesMoved'], /sayfa sonundan önceye ya da belgenin sonuna/);
    assert.match(strings.en['notes.notesMoved'], /before the next page break, or at the end of the document/);
});
