const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

// Fields Word recalculates (page numbers, cross-references, sequence numbers, tables of contents,
// dates) are written as the result Word last showed, as before, and each body field is reported as
// a fieldResults conversion note: the UYAP editor paginates on its own, and a DATE keeps the day
// the document was last opened in Word.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const run = (inner, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}${inner}</w:r>`;
const instr = text => run(`<w:instrText xml:space="preserve">${text}</w:instrText>`);
const fldChar = (type, rPr = '') => run(`<w:fldChar w:fldCharType="${type}"/>`, rPr);
/** A complex field: begin, its instruction (one w:instrText per string given), separate, the result runs, end */
const field = (instruction, result) => fldChar('begin') + [].concat(instruction).map(instr).join('') +
    fldChar('separate') + result + fldChar('end');
const simple = (instruction, result) => `<w:fldSimple w:instr="${instruction}">${result}</w:fldSimple>`;
const del = inner => `<w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z">${inner}</w:del>`;
const delRun = text => `<w:r><w:delText xml:space="preserve">${text}</w:delText></w:r>`;
const tbl = cells => '<w:tbl><w:tblGrid>' + cells.map(() => '<w:gridCol w:w="4000"/>').join('') + '</w:tblGrid>' +
    `<w:tr>${cells.map(inner => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`).join('')}</w:tr></w:tbl>`;
const textBox = inner => '<w:r><w:drawing><wp:anchor><wp:extent cx="914400" cy="914400"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    `<wps:wsp><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp>` +
    '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
const footnoteRef = id => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const endnoteRef = id => `<w:r><w:endnoteReference w:id="${id}"/></w:r>`;
const HEADING_STYLE = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>' +
    '<w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>';

const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);
const examples = parsed => (finding(parsed, 'fieldResults') || { occurrences: [] }).occurrences.map(o => o.example);

/** Text of each body paragraph, from the CDATA pool */
const bodyParagraphs = (doc, content) => [...doc.querySelectorAll('elements > paragraph')]
    .map(el => [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join(''));

test('the issue\'s reproduction: each field is written as its result, as before, and reported once', async () => {
    const cases = [
        [p(r('Sayfa ') + field(' PAGE ', r('1')) + r(' / ') + field(' NUMPAGES ', r('3'))), 'Sayfa 1 / 3', ['PAGE → 1', 'NUMPAGES → 3']],
        [p(r('Tarih: ') + field(' DATE \\@ "dd.MM.yyyy" ', r('01.12.2026'))), 'Tarih: 01.12.2026', ['DATE → 01.12.2026']],
        [p(r('bkz. s. ') + field(' PAGEREF _Ref1 \\h ', r('2'))), 'bkz. s. 2', ['PAGEREF → 2']],
        [p(r('bkz. ') + field(' REF _Ref1 \\h ', r('Madde 3'))), 'bkz. Madde 3', ['REF → Madde 3']],
        [p(r('Ek ') + field(' SEQ Ek \\* ARABIC ', r('1'))), 'Ek 1', ['SEQ → 1']],
        [p(r('Sayfa ') + simple(' PAGE ', r('1'))), 'Sayfa 1', ['PAGE → 1']]
    ];
    for (const [body, text, expected] of cases) {
        const { doc, content, parsed } = await convertBody(body);
        assert.deepEqual(bodyParagraphs(doc, content), [text]);
        assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'fieldResults', count: expected.length, examples: expected }]);
        assert.deepEqual(finding(parsed, 'fieldResults').occurrences,
            expected.map(example => ({ example, location: { kind: 'paragraph', paragraph: 1 } })));
    }
});

test('every listed field code is reported, in any case and with switches right after it', async () => {
    const codes = ['PAGE', 'NUMPAGES', 'SECTIONPAGES', 'SECTION', 'PAGEREF', 'REF', 'NOTEREF', 'STYLEREF', 'SEQ', 'TOC', 'TOA',
        'INDEX', 'DATE', 'TIME'];
    const { parsed } = await convertBody(codes.map(code => p(field(` ${code} x `, r('1')))).join('') +
        p(field(' page ', r('2'))) + p(field('PAGE\\* MERGEFORMAT', r('3'))) + p(field(' Date \\@ "yyyy"', r('2026'))));
    assert.deepEqual(examples(parsed).slice(0, 5), ['PAGE → 1', 'NUMPAGES → 1', 'SECTIONPAGES → 1', 'SECTION → 1', 'PAGEREF → 1']);
    assert.equal(finding(parsed, 'fieldResults').count, codes.length + 3);
    assert.deepEqual(finding(parsed, 'fieldResults').examples, ['PAGE → 1', 'NUMPAGES → 1', 'SECTIONPAGES → 1']);

    const tail = await convertBody(p(field(' page ', r('2'))) + p(field('PAGE\\* MERGEFORMAT', r('3'))) + p(field(' Date \\@ "yyyy"', r('2026'))));
    assert.deepEqual(examples(tail.parsed), ['PAGE → 2', 'PAGE → 3', 'DATE → 2026']);
});

test('an instruction split across several w:instrText runs is recognised', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('s. ') + field([' PAGE', 'REF _Ref', '1 \\h '], r('4'))) +
        p(r('Tarih ') + field([' D', 'ATE \\@ "dd.MM.yyyy" '], r('01.12.2026'))));
    assert.deepEqual(bodyParagraphs(doc, content), ['s. 4', 'Tarih 01.12.2026']);
    assert.deepEqual(examples(parsed), ['PAGEREF → 4', 'DATE → 01.12.2026']);
});

test('HYPERLINK, form fields and fields outside the set give no fieldResults note', async () => {
    const formField = (ffData, code, result) =>
        run(`<w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="A"/>${ffData}</w:ffData></w:fldChar>`) +
        instr(` ${code} `) + fldChar('separate') + result + fldChar('end');
    const { doc, content, parsed } = await convertBody(
        p(field(' HYPERLINK "https://example.org" ', r('https://example.org'))) +
        p(formField('<w:textInput/>', 'FORMTEXT', r('Ali'))) +
        p(formField('<w:checkBox><w:checked/></w:checkBox>', 'FORMCHECKBOX', '')) +
        p(formField('<w:ddList><w:listEntry w:val="Bir"/></w:ddList>', 'FORMDROPDOWN', '')) +
        p(field(' MERGEFIELD Ad ', r('«Ad»'))) +
        p(field(' SYMBOL 183 \\f Symbol ', r('·'))) +
        p(field(' QUOTE "metin" ', r('metin'))) +
        p(field(' REFERANS ', r('x'))) +
        p(field(' = 2+2 ', r('4'))) +
        // A bare bookmark name used as a field code isn't recognised
        p(field(' _Ref1 ', r('Madde 3'))));
    assert.deepEqual(bodyParagraphs(doc, content),
        ['https://example.org', 'Ali', '☒', 'Bir', '«Ad»', '·', 'metin', 'x', '4', 'Madde 3']);
    assert.equal(finding(parsed, 'fieldResults'), undefined);
});

test('a field nested in a reported field\'s result is covered by the outer one\'s note', async () => {
    // A REF in a PAGEREF's result, and Word's table of contents: a TOC whose entries hold
    // HYPERLINK fields holding PAGEREF fields
    const entry = (text, page) => p(field(' HYPERLINK \\l "_Toc1" ', r(text) + run('<w:tab/>') + field(' PAGEREF _Toc1 \\h ', r(page))));
    const toc = '<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr>' +
        '<w:sdtContent>' +
        p(fldChar('begin') + instr(' TOC \\o "1-3" \\h \\z \\u ') + fldChar('separate') +
            field(' HYPERLINK \\l "_Toc1" ', r('AÇIKLAMALAR') + run('<w:tab/>') + field(' PAGEREF _Toc1 \\h ', r('1')))) +
        entry('DELİLLER', '2') +
        p(field(' HYPERLINK \\l "_Toc3" ', r('SONUÇ') + run('<w:tab/>') + field(' PAGEREF _Toc3 \\h ', r('3'))) + fldChar('end')) +
        '</w:sdtContent></w:sdt>';
    const { doc, content, parsed } = await convertBody(
        p(r('bkz. ') + field(' PAGEREF _Ref1 \\h ', r('s. ') + field(' REF _Ref1 \\h ', r('2')))) + toc + p(r('Metin')));
    assert.deepEqual(bodyParagraphs(doc, content), ['bkz. s. 2', 'AÇIKLAMALAR\t1', 'DELİLLER\t2', 'SONUÇ\t3', 'Metin']);
    assert.deepEqual(finding(parsed, 'fieldResults').occurrences, [
        { example: 'PAGEREF → s. 2', location: { kind: 'paragraph', paragraph: 1 } },
        { example: 'TOC → AÇIKLAMALAR 1 DELİLLER 2 SONUÇ 3', location: { kind: 'paragraph', paragraph: 2 } }
    ]);
    assert.equal(finding(parsed, 'fieldResults').count, 2);
});

test('a field nested in a field that isn\'t reported is reported on its own', async () => {
    const { parsed } = await convertBody(
        p(field(' HYPERLINK \\l "_Ref1" ', r('bkz. s. ') + field(' PAGEREF _Ref1 ', r('5')))) +
        p(field(' MERGEFIELD Tarih ', simple(' DATE ', r('01.12.2026')))));
    assert.deepEqual(examples(parsed), ['PAGEREF → 5', 'DATE → 01.12.2026']);
});

test('a field whose result is all hidden or deleted is not reported; an empty one gives its code', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('A') + field(' PAGE ', r('1', '<w:vanish/>'))) +
        p(r('B') + field(' PAGE ', del(delRun('2')))) +
        p(r('C') + field(' PAGE ', r('3', '<w:vanish/>') + del(delRun('4')))) +
        p(r('D') + simple(' NUMPAGES ', r('5', '<w:vanish/>'))) +
        p(r('E') + field(' DATE ', '')) +
        p(r('F') + simple(' TIME ', '')) +
        // Part hidden, part shown: reported with the shown part
        p(r('G') + field(' REF _Ref1 ', r('gizli', '<w:vanish/>') + r('Madde 6'))));
    assert.deepEqual(bodyParagraphs(doc, content), ['A', 'B', 'C', 'D', 'E', 'F', 'GMadde 6']);
    assert.deepEqual(finding(parsed, 'fieldResults').occurrences.map(o => [o.example, o.location.paragraph]),
        [['DATE', 5], ['TIME', 6], ['REF → Madde 6', 7]]);
});

test('a field whose begin run is hidden but whose result shows is reported', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('Sayfa ') + fldChar('begin', '<w:vanish/>') + instr(' PAGE ') + fldChar('separate') + r('7') + fldChar('end')));
    assert.deepEqual(bodyParagraphs(doc, content), ['Sayfa 7']);
    assert.deepEqual(examples(parsed), ['PAGE → 7']);
});

test('a deleted or moved-away field is neither written nor reported', async () => {
    const moveFrom = inner => `<w:moveFrom w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z">${inner}</w:moveFrom>`;
    const deletedField = del(run('<w:fldChar w:fldCharType="begin"/>') + run('<w:delInstrText> PAGE </w:delInstrText>') +
        run('<w:fldChar w:fldCharType="separate"/>') + delRun('1') + run('<w:fldChar w:fldCharType="end"/>'));
    const { doc, content, parsed } = await convertBody(
        p(r('Sayfa ') + deletedField) + p(r('Tarih ') + moveFrom(simple(' DATE ', r('01.12.2026')))));
    assert.deepEqual(bodyParagraphs(doc, content), ['Sayfa ', 'Tarih ']);
    assert.equal(finding(parsed, 'fieldResults'), undefined);
});

test('fields in a table cell, a text box, a footnote and an endnote are reported where they are', async () => {
    const { content, parsed } = await convertBody(
        p(r('AÇIKLAMALAR'), '<w:pStyle w:val="Heading1"/>') +
        tbl([p(r('Ek')), p(r('Ek ') + field(' SEQ Ek ', r('1')))]) +
        p(r('Kutulu') + textBox(p(r('s. ') + simple(' PAGEREF _Ref2 ', r('2'))))) +
        p(r('Dipnot') + footnoteRef(1)) +
        p(r('Son') + endnoteRef(1)),
        {
            styles: HEADING_STYLE,
            footnotes: { 1: p(r('Bkz. s. ') + field(' PAGEREF _Ref3 \\h ', r('3')) + r(' ve ') + simple(' REF _Ref3 ', r('Madde 3'))) },
            endnotes: { 1: p(r('Tarih: ') + field(' DATE ', r('01.12.2026'))) }
        });
    assert.ok(content.includes('Ek 1'));
    assert.ok(content.includes('s. 2'));
    assert.ok(content.includes('Bkz. s. 3 ve Madde 3'));
    assert.ok(content.includes('Tarih: 01.12.2026'));
    const at = example => finding(parsed, 'fieldResults').occurrences.filter(o => o.example === example).map(o => o.location);
    assert.deepEqual(at('SEQ → 1'), [{ kind: 'cell', table: 1, row: 1, cell: 2, heading: 'AÇIKLAMALAR' }]);
    assert.deepEqual(at('PAGEREF → 2'), [{ kind: 'paragraph', paragraph: 2, heading: 'AÇIKLAMALAR' }]);
    const inFootnote = { kind: 'paragraph', paragraph: 3, heading: 'AÇIKLAMALAR', note: { kind: 'footnote' } };
    assert.deepEqual(at('PAGEREF → 3'), [inFootnote]);
    assert.deepEqual(at('REF → Madde 3'), [inFootnote]);
    assert.deepEqual(at('DATE → 01.12.2026'), [{ kind: 'paragraph', paragraph: 4, heading: 'AÇIKLAMALAR', note: { kind: 'endnote' } }]);
    assert.equal(finding(parsed, 'fieldResults').count, 5);
});

test('a field in a footnote is reported once per reference to the note', async () => {
    const { parsed } = await convertBody(p(r('Bir') + footnoteRef(1)) + p(r('İki') + footnoteRef(1)),
        { footnotes: { 1: p(r('Bkz. s. ') + field(' PAGEREF _Ref3 \\h ', r('3'))) } });
    assert.deepEqual(finding(parsed, 'fieldResults').occurrences, [
        { example: 'PAGEREF → 3', location: { kind: 'paragraph', paragraph: 1, note: { kind: 'footnote' } } },
        { example: 'PAGEREF → 3', location: { kind: 'paragraph', paragraph: 2, note: { kind: 'footnote' } } }
    ]);
});

test('a header\'s date is written and reported there; a page number is the UDF\'s own, noted as pageNumbers', async () => {
    const parts = [
        { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p(r('Tarih ') + field(' DATE ', r('01.12.2026'))) },
        { name: 'footer1.xml', root: 'ftr', type: 'footer', id: 'rIdFooter1', inner: p(r('Sayfa ') + simple(' PAGE ', r('1'))) }
    ];
    const sectPr = '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:footerReference w:type="default" r:id="rIdFooter1"/>';
    const { content, parsed } = await convertBody(p(r('Gövde')), { parts, sectPr });
    assert.equal(content, 'Tarih 01.12.2026Gövde\u200B');
    assert.deepEqual(plain(parsed.findings).map(f => [f.code, f.examples, f.occurrences[0].location]), [
        ['pageNumbers', [], { kind: 'document' }], ['fieldResults', ['DATE → 01.12.2026'], { kind: 'header' }]
    ]);
});

test('a field in a branch of mc:AlternateContent that isn\'t read is not reported', async () => {
    const alternate = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
        `<mc:Choice Requires="w14">${field(' PAGE ', r('1'))}</mc:Choice>` +
        `<mc:Fallback>${field(' NUMPAGES ', r('9'))}</mc:Fallback></mc:AlternateContent>`;
    const { parsed } = await convertBody(p(r('Sayfa ') + alternate));
    assert.equal(examples(parsed).length, 1);
});

test('whether a result in a table cell shows follows the cell\'s table style, conditional formats included', async () => {
    const NORMAL = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
    const tableStyle = (id, inner) => `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/>${inner}</w:style>`;
    const styles = NORMAL +
        tableStyle('Gizli', '<w:rPr><w:vanish/></w:rPr>') +
        tableStyle('BaslikGizli', '<w:tblStylePr w:type="firstRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr>') +
        '<w:style w:type="paragraph" w:styleId="Goster"><w:name w:val="Goster"/><w:basedOn w:val="Normal"/><w:rPr><w:vanish w:val="0"/></w:rPr></w:style>';
    const table = (style, rows) => `<w:tbl><w:tblPr><w:tblStyle w:val="${style}"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>` +
        rows.map(cell => `<w:tr><w:tc>${cell}</w:tc></w:tr>`).join('') + '</w:tbl>';
    const { content, parsed } = await convertBody(
        // Hidden by the table style; shown again where the paragraph style turns it off
        table('Gizli', [p(r('A ') + field(' PAGE ', r('1'))), p(r('B ') + field(' NUMPAGES ', r('2')), '<w:pStyle w:val="Goster"/>')]) +
        p(r('ara')) +
        // Hidden in the first row only, by its conditional format
        table('BaslikGizli', [p(r('C ') + field(' SEQ Ek ', r('3'))), p(r('D ') + field(' DATE ', r('4')))]),
        { styles });
    assert.ok(!content.includes('A 1') && content.includes('B 2'));
    assert.ok(!content.includes('C 3') && content.includes('D 4'));
    assert.deepEqual(finding(parsed, 'fieldResults').occurrences, [
        { example: 'NUMPAGES → 2', location: { kind: 'cell', table: 1, row: 2, cell: 1 } },
        { example: 'DATE → 4', location: { kind: 'cell', table: 2, row: 2, cell: 1 } }
    ]);
});

test('a text box anchored in a field\'s result is a story of its own: its fields are reported on their own', async () => {
    const { content, parsed } = await convertBody(
        p(r('bkz. ') + field(' REF _Ref1 \\h ', r('Madde 3') + textBox(p(r('Tarih ') + field(' DATE ', r('03.12.2026')))))));
    assert.ok(content.includes('Tarih 03.12.2026'));
    assert.deepEqual(finding(parsed, 'fieldResults').occurrences, [
        { example: 'REF → Madde 3', location: { kind: 'paragraph', paragraph: 1 } },
        { example: 'DATE → 03.12.2026', location: { kind: 'paragraph', paragraph: 1 } }
    ]);
});

test('a result that is a phonetic guide shows by its base text', async () => {
    const ruby = (base, guide) => `<w:r><w:ruby><w:rubyPr/><w:rt>${r(guide)}</w:rt><w:rubyBase>${base}</w:rubyBase></w:ruby></w:r>`;
    const { parsed } = await convertBody(
        p(r('gizli okunuş için bkz. ') + field(' REF _Ref1 ', ruby(r('漢', '<w:vanish/>'), r('かん')))) +
        p(r('görünür okunuş için bkz. ') + field(' REF _Ref2 ', ruby(r('字'), r('じ')))));
    assert.deepEqual(finding(parsed, 'fieldResults').occurrences, [{ example: 'REF → 字', location: { kind: 'paragraph', paragraph: 2 } }]);
});

test('the value a SET or ASK field stores, which Word never shows, is left out wherever it stands', async () => {
    const answer = field(' ASK Tanik "Tanığın adı?" ', '<w:bookmarkStart w:id="5" w:name="Tanik"/>' + r('Gizli Yanıt') + '<w:bookmarkEnd w:id="5"/>');
    const amount = field([' SE', 'T Tutar "45.000" '], r('45.000 TL') + run('<w:tab/>'));
    const once = simple(' set Tutar &quot;45.000&quot; ', r('45.000 TL') + textBox(p(r('Kutuda gizli'))));
    const equation = field(' SET Oran "1" ', '<m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath>');
    const nested = field(' SET Tarih "1" ', field(' DATE ', r('01.12.2026')) + r(' günü'));
    for (const hidden of [answer, amount, once, equation, nested, answer + amount + once]) {
        const { content, parsed, doc } = await convertBody(p(hidden + r('Gövde')) + tbl([p(r('Hücre') + hidden)]) + p(r('kutu ') + textBox(p(r('Kutu') + hidden))) +
            p(r('Not') + footnoteRef(1) + endnoteRef(1)), {
            footnotes: { 1: p(hidden + r('Dipnot')) }, endnotes: { 1: p(r('Sonnot') + hidden) },
            parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p(r('Büro') + hidden) }],
            sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>'
        });
        assert.doesNotMatch(content, /Gizli|gizli|45\.000|x=1|2026|günü|\t/);
        assert.equal(bodyParagraphs(doc, content)[0], 'Gövde');
        for (const text of ['Büro', 'Hücre', 'Kutu', 'Dipnot', 'Sonnot']) assert.ok(content.includes(text), text);
        assert.deepEqual(plain(parsed.findings).map(f => f.code).filter(code => !['headersFooters', 'headerFooterOnEveryPage'].includes(code)).sort(),
            ['notesMoved', 'textBoxes']);
    }
});

test('what a SET or ASK field gives its bookmark still shows where a field names it, and in the field around it', async () => {
    const set = field(' SET Tutar "45.000" ', r('45.000'));
    const cases = [
        [p(set + r('Bedel: ') + field(' REF Tutar ', r('45.000 TL'))), ['Bedel: 45.000 TL']],
        [p(set + r('Bedel: ') + field(' Tutar ', r('45.000 TL'))), ['Bedel: 45.000 TL']],
        [p(field(` IF 1 = 1 "${''}" `, set + r('ödendi'))), ['ödendi']],
        [p(fldChar('begin') + instr(' IF 1 = 1 ') + set + instr(' "a" "b" ') + fldChar('separate') + r('ödendi') + fldChar('end')), ['ödendi']],
        // A result over several paragraphs: Word shows none of it, their marks included
        [p(r('Önce ') + fldChar('begin') + instr(' SET Metin "a" ') + fldChar('separate') + r('bir')) + p(r('iki')) + p(r('üç') + fldChar('end') + r('sonra')), ['Önce sonra']]
    ];
    for (const [body, expected] of cases) {
        const { doc, content } = await convertBody(body);
        assert.deepEqual(bodyParagraphs(doc, content), expected);
    }
});

test('a SET field that never ends hides nothing of the document after it', async () => {
    const open = fldChar('begin') + instr(' SET Tutar "1" ') + fldChar('separate') + r('1 ');
    const alone = await convertBody(p(open + r('Metin')) + p(r('Sayfa ') + field(' PAGE ', r('3'))) + p(r('Son')));
    assert.deepEqual(bodyParagraphs(alone.doc, alone.content), ['1 Metin', 'Sayfa 3', 'Son']);
    // The end of the field around it is taken for its own, but not that field's result
    const inside = await convertBody(p(fldChar('begin') + instr(' IF 1 = 1 ') + open + fldChar('separate') + r('ödendi') + fldChar('end') + r(' Metin')) + p(r('Son')));
    assert.match(inside.content, /ödendi Metin/);
    assert.match(inside.content, /Son/);
    // Begun in the result of a field around it, whose end it takes: neither that result nor what it holds is hidden
    const inResult = await convertBody(p(fldChar('begin') + instr(' TOC ') + fldChar('separate') + r('Bir ') + open) + tbl([p(r('Hücre'))]) +
        p(r('İki')) + p(fldChar('end') + r('Metin')));
    assert.deepEqual(bodyParagraphs(inResult.doc, inResult.content), ['Bir 1 ', 'İki', 'Metin']);
    assert.match(inResult.content, /Hücre/);
    // In the instruction of a field that ends, the value stays out even when a field around both never ends
    const inInstruction = await convertBody(p(fldChar('begin') + instr(' TOC ') + fldChar('separate') + r('Bir ') + fldChar('begin') + instr(' IF ') +
        field(' SET Tutar "1" ', r('gizli')) + instr(' = 1 ') + fldChar('separate') + r('ödendi') + fldChar('end')) + p(r('Son')));
    assert.deepEqual(bodyParagraphs(inInstruction.doc, inInstruction.content), ['Bir ödendi', 'Son']);
});
