const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, buildDocx } = require('./helpers');
const { PAGE_URL, loadPage, fileOf } = require('./helpers/page');

// The main document of a mail merge holds MERGEFIELD fields (and ADDRESSBLOCK, GREETINGLINE, NEXT...),
// which Word shows as «AdSoyad», or with Preview Results on as one record's data. Their stored
// result is written as before, as Word prints it, and each field is reported as a mergeFields
// conversion note, so a merge template isn't filed as if it were the finished petition.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const run = (inner, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}${inner}</w:r>`;
const instr = text => run(`<w:instrText xml:space="preserve">${text}</w:instrText>`);
const fldChar = type => run(`<w:fldChar w:fldCharType="${type}"/>`);
/**
 * A complex field: begin, its instruction (strings as w:instrText runs, anything starting with < as
 * given, such as a nested field), separate, the result runs, end
 */
const field = (instruction, result) => fldChar('begin') +
    [].concat(instruction).map(part => part.startsWith('<') ? part : instr(part)).join('') +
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
const occurrences = (parsed, code = 'mergeFields') => (finding(parsed, code) || { occurrences: [] }).occurrences;
const examples = (parsed, code = 'mergeFields') => occurrences(parsed, code).map(o => o.example);
const at = paragraph => ({ kind: 'paragraph', paragraph });

/** Text of each body paragraph, from the CDATA pool */
const bodyParagraphs = (doc, content) => [...doc.querySelectorAll('elements > paragraph')]
    .map(el => [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join(''));

test('the issue\'s reproduction: each merge field is written as before and reported once', async () => {
    const cases = [
        [p(r('Sayın ') + field(' MERGEFIELD AdSoyad ', r('«AdSoyad»'))), 'Sayın «AdSoyad»', 'MERGEFIELD AdSoyad → «AdSoyad»'],
        [p(simple(' MERGEFIELD Borçlu ', r('«Borçlu»'))), '«Borçlu»', 'MERGEFIELD Borçlu → «Borçlu»'],
        // Preview Results on: one record's data is the result
        [p(r('Borçlu: ') + field(' MERGEFIELD Borçlu ', r('Ahmet Yılmaz'))), 'Borçlu: Ahmet Yılmaz', 'MERGEFIELD Borçlu → Ahmet Yılmaz'],
        [p(r('A') + field(' NEXT ', '')), 'A', 'NEXT']
    ];
    for (const [body, text, example] of cases) {
        const { doc, content, parsed } = await convertBody(body);
        assert.deepEqual(bodyParagraphs(doc, content), [text]);
        assert.deepEqual(plain(parsed.findings).map(f => f.code), ['mergeFields']);
        assert.deepEqual(finding(parsed, 'mergeFields'), {
            code: 'mergeFields', count: 1, examples: [example], occurrences: [{ example, location: at(1) }]
        });
    }
});

test('every merge field code is reported, in any case, with its switches and a quoted name', async () => {
    const cases = [
        [field(' ADDRESSBLOCK \\f "&lt;&lt;_TITLE0_ &gt;&gt;&lt;&lt;_FIRST0_&gt;&gt;" ', r('Ahmet Yılmaz')), 'ADDRESSBLOCK → Ahmet Yılmaz'],
        [field(' GREETINGLINE \\f "&lt;&lt;_GREETING_ &gt;&gt;" ', r('Sayın Ahmet Yılmaz,')), 'GREETINGLINE → Sayın Ahmet Yılmaz,'],
        [field(' MERGEREC ', r('3')), 'MERGEREC → 3'],
        [field(' MERGESEQ ', r('2')), 'MERGESEQ → 2'],
        [field(' NEXT ', ''), 'NEXT'],
        [field(' NEXTIF Tutar &gt; 0 ', ''), 'NEXTIF'],
        [field(' SKIPIF Tutar = 0 ', ''), 'SKIPIF'],
        [field(' mergefield Dosya ', r('«Dosya»')), 'MERGEFIELD Dosya → «Dosya»'],
        [field(' Next ', ''), 'NEXT'],
        [field('MERGEFIELD Tarih\\@ "dd.MM.yyyy" \\* MERGEFORMAT', r('«Tarih»')), 'MERGEFIELD Tarih → «Tarih»'],
        [field(' MERGEFIELD "Ad Soyad" ', r('«Ad Soyad»')), 'MERGEFIELD Ad Soyad → «Ad Soyad»'],
        // An instruction split across several w:instrText runs
        [field([' MERGE', 'FIELD Bor', 'çlu '], r('«Borçlu»')), 'MERGEFIELD Borçlu → «Borçlu»'],
        [simple(' GREETINGLINE ', r('Sayın Ahmet Yılmaz,')), 'GREETINGLINE → Sayın Ahmet Yılmaz,']
    ];
    for (const [fieldXml, example] of cases) {
        const { parsed } = await convertBody(p(r('Metin ') + fieldXml));
        assert.deepEqual(occurrences(parsed), [{ example, location: at(1) }], example);
    }
});

test('two merge fields in one paragraph count 2, with both examples', async () => {
    const { doc, content, parsed } = await convertBody(
        p(field(' MERGEFIELD Borçlu ', r('«Borçlu»')) + r(' adına ') + simple(' MERGEFIELD Tutar ', r('«Tutar»')) + r(' TL')));
    assert.deepEqual(bodyParagraphs(doc, content), ['«Borçlu» adına «Tutar» TL']);
    assert.deepEqual(finding(parsed, 'mergeFields'), {
        code: 'mergeFields', count: 2, examples: ['MERGEFIELD Borçlu → «Borçlu»', 'MERGEFIELD Tutar → «Tutar»'],
        occurrences: [{ example: 'MERGEFIELD Borçlu → «Borçlu»', location: at(1) }, { example: 'MERGEFIELD Tutar → «Tutar»', location: at(1) }]
    });
});

test('an IF choosing by a merge field is reported once, as the IF, with the text it shows', async () => {
    const ifField = field([' IF ', field(' MERGEFIELD Cinsiyet ', r('E')), ' = "E" "Sayın Bay" "Sayın Bayan" '], r('Sayın Bay'));
    const { doc, content, parsed } = await convertBody(p(ifField) + p(r('Önce ') + ifField + r(' sonra')));
    assert.deepEqual(bodyParagraphs(doc, content), ['Sayın Bay', 'Önce Sayın Bay sonra']);
    assert.deepEqual(occurrences(parsed), [{ example: 'IF → Sayın Bay', location: at(1) }, { example: 'IF → Sayın Bay', location: at(2) }]);

    // A merge field two deep in the instruction, and a merge field in the result of a field in the
    // instruction, still make the outer field one
    const deep = field([' IF ', field([' IF ', field(' MERGEFIELD A ', r('x')), ' = "x" "Bir" "İki" '], r('Bir')), ' = "Bir" "Evet" "Hayır" '],
        r('Evet'));
    const viaResult = field([' IF ', field(' QUOTE ', field(' MERGEFIELD B ', r('y'))), ' = "y" "Var" "Yok" '], r('Var'));
    const nested = await convertBody(p(deep) + p(viaResult));
    assert.deepEqual(examples(nested.parsed), ['IF → Evet', 'IF → Var']);

    // An IF with no merge field in its instruction isn't a merge field
    const plainIf = await convertBody(p(field(' IF 1 = 1 "Evet" "Hayır" ', r('Evet'))));
    assert.equal(finding(plainIf.parsed, 'mergeFields'), undefined);
});

test('a formula or IF choosing by a simple merge field is reported once, with its code', async () => {
    const formula = field([' = ', field(' MERGEFIELD Tutar ', r('1000')), ' * 1,18 \\# "#.##0,00" '], r('1.180,00'));
    const simpleIn = field([' IF ', simple(' MERGEFIELD Cinsiyet ', r('E')), ' = "E" "Sayın Bay" "Sayın Bayan" '], r('Sayın Bay'));
    const { doc, content, parsed } = await convertBody(p(r('Toplam: ') + formula) + p(simpleIn));
    assert.deepEqual(bodyParagraphs(doc, content), ['Toplam: 1.180,00', 'Sayın Bay']);
    assert.deepEqual(occurrences(parsed), [{ example: '= → 1.180,00', location: at(1) }, { example: 'IF → Sayın Bay', location: at(2) }]);
});

test('an IF choosing by a merge field is reported in a table cell, a text box, a footnote and an endnote', async () => {
    const ifField = field([' IF ', field(' MERGEFIELD Cinsiyet ', r('E')), ' = "E" "Sayın Bay" "Sayın Bayan" '], r('Sayın Bay'));
    const { parsed } = await convertBody(
        tbl([p(r('Hitap')), p(ifField)]) +
        p(r('Kutulu') + textBox(p(ifField) + p(field(' MERGEFIELD Dosya ', r('«Dosya»'))))) +
        p(r('Dipnot') + footnoteRef(1)) +
        p(r('Son') + endnoteRef(1)),
        { footnotes: { 1: p(ifField) }, endnotes: { 1: p(ifField) } });
    // Notes' findings are recorded as the notes are read, before the body's fields are reported
    const key = o => JSON.stringify(o);
    assert.deepEqual(occurrences(parsed).map(key).sort(), [
        { example: 'IF → Sayın Bay', location: { kind: 'cell', table: 1, row: 1, cell: 2 } },
        { example: 'IF → Sayın Bay', location: at(1) },
        { example: 'MERGEFIELD Dosya → «Dosya»', location: at(1) },
        { example: 'IF → Sayın Bay', location: { ...at(2), note: { kind: 'footnote' } } },
        { example: 'IF → Sayın Bay', location: { ...at(3), note: { kind: 'endnote' } } }
    ].map(key).sort());
    assert.equal(finding(parsed, 'mergeFields').count, 5);
});

test('in a field that never ends, the IF whose result is written is the one reported', async () => {
    const ifField = field([' IF ', field(' MERGEFIELD C ', r('E')), ' = "E" "Bay" "Bayan" '], r('Bay'));
    const { content, parsed } = await convertBody(p(r('Önce ') + fldChar('begin') + instr(' QUOTE ') + ifField + r(' devam')));
    assert.ok(content.includes('Önce Bay devam'), content);
    assert.deepEqual(examples(parsed), ['IF → Bay']);
});

test('a merge field nested in a reported merge field\'s result is covered by the outer one', async () => {
    const { parsed } = await convertBody(
        p(field(' MERGEFIELD Dış ', r('Önce ') + field(' MERGEFIELD İç ', r('«İç»')))) +
        // In another field's result, a merge field is reported on its own
        p(field(' HYPERLINK "https://example.org" ', field(' MERGEFIELD Adres ', r('«Adres»')))));
    assert.deepEqual(examples(parsed), ['MERGEFIELD Dış → Önce «İç»', 'MERGEFIELD Adres → «Adres»']);
});

test('merge fields in a table cell, a text box, a footnote and an endnote are reported where they are', async () => {
    const { content, parsed } = await convertBody(
        p(r('AÇIKLAMALAR'), '<w:pStyle w:val="Heading1"/>') +
        tbl([p(r('Tutar')), p(field(' MERGEFIELD Tutar ', r('«Tutar»')))]) +
        p(r('Kutulu') + textBox(p(simple(' MERGEFIELD Alacaklı ', r('«Alacaklı»'))))) +
        p(r('Dipnot') + footnoteRef(1)) +
        p(r('Son') + endnoteRef(1)),
        {
            styles: HEADING_STYLE,
            footnotes: { 1: p(field(' MERGEFIELD Dosya ', r('«Dosya»'))) },
            endnotes: { 1: p(r('Ek: ') + simple(' MERGEFIELD Ek ', r('«Ek»'))) }
        });
    for (const text of ['«Tutar»', '«Alacaklı»', '«Dosya»', 'Ek: «Ek»']) assert.ok(content.includes(text), text);
    const where = example => occurrences(parsed).filter(o => o.example === example).map(o => o.location);
    assert.deepEqual(where('MERGEFIELD Tutar → «Tutar»'), [{ kind: 'cell', table: 1, row: 1, cell: 2, heading: 'AÇIKLAMALAR' }]);
    assert.deepEqual(where('MERGEFIELD Alacaklı → «Alacaklı»'), [{ kind: 'paragraph', paragraph: 2, heading: 'AÇIKLAMALAR' }]);
    assert.deepEqual(where('MERGEFIELD Dosya → «Dosya»'),
        [{ kind: 'paragraph', paragraph: 3, heading: 'AÇIKLAMALAR', note: { kind: 'footnote' } }]);
    assert.deepEqual(where('MERGEFIELD Ek → «Ek»'),
        [{ kind: 'paragraph', paragraph: 4, heading: 'AÇIKLAMALAR', note: { kind: 'endnote' } }]);
    assert.equal(finding(parsed, 'mergeFields').count, 4);
});

test('a merge field whose result is all hidden or deleted, or that is itself deleted, is not reported', async () => {
    const deletedField = del(run('<w:fldChar w:fldCharType="begin"/>') + run('<w:delInstrText> MERGEFIELD Ad </w:delInstrText>') +
        run('<w:fldChar w:fldCharType="separate"/>') + delRun('«Ad»') + run('<w:fldChar w:fldCharType="end"/>'));
    const { doc, content, parsed } = await convertBody(
        p(r('A') + field(' MERGEFIELD Ad ', r('«Ad»', '<w:vanish/>'))) +
        p(r('B') + field(' MERGEFIELD Ad ', del(delRun('«Ad»')))) +
        p(r('C') + simple(' MERGEFIELD Ad ', r('«Ad»', '<w:vanish/>'))) +
        p(r('D') + deletedField));
    assert.deepEqual(bodyParagraphs(doc, content), ['A', 'B', 'C', 'D']);
    assert.equal(finding(parsed, 'mergeFields'), undefined);
});

test('a merge field in a branch of mc:AlternateContent that isn\'t read is not reported', async () => {
    const alternate = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
        `<mc:Choice Requires="w14">${field(' MERGEFIELD Bir ', r('«Bir»'))}</mc:Choice>` +
        `<mc:Fallback>${field(' MERGEFIELD İki ', r('«İki»'))}</mc:Fallback></mc:AlternateContent>`;
    const { parsed } = await convertBody(p(alternate));
    assert.equal(examples(parsed).length, 1);
});

test('header and footer merge fields are written as Word shows them and reported there', async () => {
    const parts = [
        { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p(r('Dosya ') + field(' MERGEFIELD Dosya ', r('«Dosya»'))) },
        { name: 'footer1.xml', root: 'ftr', type: 'footer', id: 'rIdFooter1', inner: p(simple(' MERGEFIELD Borçlu ', r('«Borçlu»'))) }
    ];
    const sectPr = '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:footerReference w:type="default" r:id="rIdFooter1"/>';
    const { content, parsed } = await convertBody(p(r('Gövde')), { parts, sectPr });
    assert.equal(content, 'Dosya «Dosya»Gövde«Borçlu»');
    assert.deepEqual(plain(parsed.findings).map(f => [f.code, f.occurrences.map(o => o.location)]),
        [['mergeFields', [{ kind: 'header' }, { kind: 'footer' }]]]);
});

test('REF, MACROBUTTON and HYPERLINK fields give no mergeFields note, and keep their own', async () => {
    const { parsed } = await convertBody(
        p(r('bkz. ') + field(' REF _Ref1 \\h ', r('Madde 3'))) +
        p(fldChar('begin') + instr(' MACROBUTTON NoMacro [Davacı adı] ') + fldChar('end')) +
        p(field(' HYPERLINK "https://example.org" ', r('https://example.org'))) +
        p(field(' FILLIN "Ad?" ', r('Ali'))) +
        p(field(' ASK Ad "Ad?" ', '')) +
        p(field(' DOCVARIABLE Ad ', r('Ali'))));
    assert.equal(finding(parsed, 'mergeFields'), undefined);
    assert.deepEqual(examples(parsed, 'fieldResults'), ['REF → Madde 3']);
    assert.deepEqual(examples(parsed, 'placeholderText'), ['[Davacı adı]']);
});

test('a merge field and a field Word recalculates in its result give both notes', async () => {
    const { parsed } = await convertBody(p(field(' MERGEFIELD Tarih ', simple(' DATE ', r('01.12.2026')))));
    assert.deepEqual(examples(parsed), ['MERGEFIELD Tarih → 01.12.2026']);
    assert.deepEqual(examples(parsed, 'fieldResults'), ['DATE → 01.12.2026']);
});

test('the page lists the note under content changes in both languages, and the receipt includes it', async () => {
    const body = p(r('Sayın ') + field(' MERGEFIELD AdSoyad ', r('«AdSoyad»'))) +
        p(r('Tam satır'), '<w:spacing w:line="360" w:lineRule="exact"/>');
    for (const lang of ['tr', 'en']) {
        const { window, document, strings, run } = await loadPage({ url: `${PAGE_URL}?lang=${lang}`, app: true });
        assert.ok(strings[lang]['notes.mergeFields'], lang);
        window.app.processFile(fileOf('dilekce.docx', await buildDocx(body)));
        await window.app.handleConvert();
        const tiers = [...document.querySelectorAll('#conversionNotesList > .conversion-notes-tier')].map(group =>
            [group.dataset.tier, [...group.querySelectorAll('li.conversion-note')].map(item => item.dataset.code)]);
        assert.deepEqual(tiers, [['content', ['mergeFields']], ['layout', ['lineSpacing']]]);
        const note = document.querySelector('li.conversion-note[data-code="mergeFields"]');
        assert.ok(note.textContent.includes(strings[lang]['notes.mergeFields']), note.textContent);
        assert.ok(note.textContent.includes('MERGEFIELD AdSoyad → «AdSoyad»'), note.textContent);

        const receipt = run('buildReceipt')({
            source: { name: 'dilekce.docx', size: '1 KB', lastModified: 0, output: 'dilekce.udf' }, convertedAt: 0,
            findings: [{ code: 'mergeFields', count: 1, examples: ['MERGEFIELD AdSoyad → «AdSoyad»'] }]
        });
        assert.ok(receipt.includes(`* ${strings[lang]['notes.mergeFields']}`), receipt);
        assert.ok(receipt.includes('MERGEFIELD AdSoyad → «AdSoyad»'), receipt);
    }
});
