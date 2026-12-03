const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf } = require('./helpers');

// A content control (w:sdt) left unfilled shows its placeholder text (w:sdtPr/w:showingPlcHdr), such as
// "Metin girmek için buraya tıklayın.". It is written as Word shows it, as before, and each control is
// reported once as a placeholderText conversion note, so a petition isn't filed with it unnoticed.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
/** A content control: its w:sdtPr content, then its content (runs inline, paragraphs or rows or cells around them) */
const sdt = (sdtPr, content) => `<w:sdt><w:sdtPr><w:alias w:val="Alan"/>${sdtPr}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const PLACEHOLDER = '<w:showingPlcHdr/>';
const unfilled = content => sdt(PLACEHOLDER, content);
const tc = inner => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
const tbl = rows => '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' + rows.join('') + '</w:tbl>';
const tr = cells => `<w:tr>${cells.join('')}</w:tr>`;
const textBox = inner => '<w:r><w:drawing><wp:anchor><wp:extent cx="914400" cy="914400"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    `<wps:wsp><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp>` +
    '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
const footnoteRef = id => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const HEADING_STYLE = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>' +
    '<w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>';
const TEXT = 'Metin girmek için buraya tıklayın.';
const DATE = 'Tarih seçmek için tıklayın.';

const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);
const codes = parsed => plain(parsed.findings).map(f => f.code);
const occurrences = parsed => (finding(parsed, 'placeholderText') || { occurrences: [] }).occurrences;

/** Text of each body paragraph, from the CDATA pool */
const bodyParagraphs = (doc, content) => [...doc.querySelectorAll('elements > paragraph')]
    .map(el => [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join(''));

test('an inline control showing its placeholder is written as it is and reported once at its paragraph', async () => {
    const { doc, content, parsed } = await convertBody(p(r('Davacı: ') + unfilled(r(TEXT))));
    assert.deepEqual(bodyParagraphs(doc, content), [`Davacı: ${TEXT}`]);
    assert.deepEqual(codes(parsed), ['placeholderText']);
    assert.deepEqual(finding(parsed, 'placeholderText'), {
        code: 'placeholderText', count: 1, examples: [TEXT],
        occurrences: [{ example: TEXT, location: { kind: 'paragraph', paragraph: 1 } }]
    });
});

test('a control whose placeholder runs over several runs is one finding with its whole text', async () => {
    const { parsed } = await convertBody(p(unfilled(r('Metin girmek ', '<w:rStyle w:val="PlaceholderText"/>') + r('için buraya tıklayın.'))));
    assert.deepEqual(occurrences(parsed), [{ example: TEXT, location: { kind: 'paragraph', paragraph: 1 } }]);
});

test('a block control showing its placeholder gives one finding, at its first paragraph', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('Giriş')) + unfilled(p(r(DATE))) +
        unfilled(p(r('Birinci satır')) + p(r('İkinci satır'))) + p(r('Son')));
    assert.deepEqual(bodyParagraphs(doc, content), ['Giriş', DATE, 'Birinci satır', 'İkinci satır', 'Son']);
    assert.equal(finding(parsed, 'placeholderText').count, 2);
    assert.deepEqual(occurrences(parsed), [
        { example: DATE, location: { kind: 'paragraph', paragraph: 2 } },
        { example: 'Birinci satır İkinci satır', location: { kind: 'paragraph', paragraph: 3 } }
    ]);
});

test('a placeholder in a table cell is located at its table, row and cell', async () => {
    const { content, parsed } = await convertBody(
        p(r('TARAFLAR'), '<w:pStyle w:val="Heading1"/>') +
        tbl([
            tr([tc(p(r('Davacı'))), tc(p(unfilled(r(TEXT))))]),
            tr([tc(p(r('Tarih'))), tc(unfilled(p(r(DATE))))]),
            // A control around a whole row, and one around a cell
            unfilled(tr([tc(p(r('Satır'))), tc(p(r('denetimi')))])),
            tr([tc(p(r('Hücre'))), unfilled(tc(p(r('denetimi'))))])
        ]),
        { styles: HEADING_STYLE });
    assert.ok(content.includes(TEXT) && content.includes(DATE));
    assert.deepEqual(occurrences(parsed), [
        { example: TEXT, location: { kind: 'cell', table: 1, row: 1, cell: 2, heading: 'TARAFLAR' } },
        { example: DATE, location: { kind: 'cell', table: 1, row: 2, cell: 2, heading: 'TARAFLAR' } },
        { example: 'Satır denetimi', location: { kind: 'cell', table: 1, row: 3, cell: 1, heading: 'TARAFLAR' } },
        { example: 'denetimi', location: { kind: 'cell', table: 1, row: 4, cell: 2, heading: 'TARAFLAR' } }
    ]);
});

test('a block control around a table is reported once, at its first cell', async () => {
    const { parsed } = await convertBody(unfilled(tbl([tr([tc(p(r('Ad'))), tc(p(r('Soyad')))])])));
    assert.deepEqual(occurrences(parsed), [{ example: 'Ad Soyad', location: { kind: 'cell', table: 1, row: 1, cell: 1 } }]);
});

test('a filled control gives no finding and its text is unchanged', async () => {
    for (const sdtPr of ['', '<w:showingPlcHdr w:val="0"/>', '<w:showingPlcHdr w:val="false"/>', '<w:showingPlcHdr w:val="off"/>']) {
        const { doc, content, parsed } = await convertBody(p(r('Davacı: ') + sdt(sdtPr, r('Ali Veli'))) + sdt(sdtPr, p(r('01.12.2026'))));
        assert.deepEqual(bodyParagraphs(doc, content), ['Davacı: Ali Veli', '01.12.2026'], sdtPr);
        assert.deepEqual(codes(parsed), [], sdtPr);
    }
});

test('w:showingPlcHdr w:val="1" or "true" is on', async () => {
    for (const val of ['1', 'true', 'on']) {
        const { parsed } = await convertBody(p(sdt(`<w:showingPlcHdr w:val="${val}"/>`, r(TEXT))));
        assert.equal(finding(parsed, 'placeholderText').count, 1, val);
    }
});

test('an empty placeholder control gives no finding', async () => {
    const { parsed } = await convertBody(
        p(r('Davacı: ') + unfilled('')) + p(r('Ad: ') + unfilled(r('   '))) + unfilled(p('')) + p(sdt(PLACEHOLDER, '').replace('<w:sdtContent></w:sdtContent>', '')));
    assert.equal(finding(parsed, 'placeholderText'), undefined);
});

test('two unfilled controls in one paragraph count 2, with both examples', async () => {
    const { doc, content, parsed } = await convertBody(p(r('Davacı: ') + unfilled(r(TEXT)) + r(' Tarih: ') + unfilled(r(DATE))));
    assert.deepEqual(bodyParagraphs(doc, content), [`Davacı: ${TEXT} Tarih: ${DATE}`]);
    const found = finding(parsed, 'placeholderText');
    assert.equal(found.count, 2);
    assert.deepEqual(found.examples, [TEXT, DATE]);

    // The same placeholder twice counts twice, with one example
    const twice = await convertBody(p(unfilled(r(TEXT)) + r(' / ') + unfilled(r(TEXT))));
    assert.equal(finding(twice.parsed, 'placeholderText').count, 2);
    assert.deepEqual(finding(twice.parsed, 'placeholderText').examples, [TEXT]);
});

test('a placeholder in a text box is located at the paragraph anchoring it, and reported once', async () => {
    const { content, parsed } = await convertBody(p(r('Kutulu') + textBox(p(r('Ad: ') + unfilled(r(TEXT))))) + p(r('Sonra')));
    assert.ok(content.includes(`Ad: ${TEXT}`));
    assert.deepEqual(occurrences(parsed), [{ example: TEXT, location: { kind: 'paragraph', paragraph: 1 } }]);
    assert.equal(finding(parsed, 'placeholderText').count, 1);
});

test('a hidden or deleted placeholder is not reported', async () => {
    const del = inner => `<w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z">${inner}</w:del>`;
    const { parsed } = await convertBody(
        p(r('Ad: ') + unfilled(r(TEXT, '<w:vanish/>'))) +
        p(r('Soyad: ') + del(unfilled(`<w:r><w:delText>${TEXT}</w:delText></w:r>`))));
    assert.equal(finding(parsed, 'placeholderText'), undefined);
});

test('a placeholder in a footnote is reported with the note\'s location', async () => {
    const { content, parsed } = await convertBody(p(r('Dipnot') + footnoteRef(1)),
        { footnotes: { 1: p(r('Bkz. ') + unfilled(r(TEXT))) } });
    assert.ok(content.includes(`Bkz. ${TEXT}`));
    assert.deepEqual(occurrences(parsed), [{ example: TEXT, location: { kind: 'paragraph', paragraph: 1, note: { kind: 'footnote' } } }]);
});

test('a placeholder in the converted header or footer is located there', async () => {
    const parts = [
        { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p(r('Büro: ') + unfilled(r(TEXT))) },
        { name: 'footer1.xml', root: 'ftr', type: 'footer', id: 'rIdFooter1', inner: unfilled(p(r(DATE))) }
    ];
    const sectPr = '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:footerReference w:type="default" r:id="rIdFooter1"/>';
    const { content, parsed } = await convertBody(p(r('Gövde')), { parts, sectPr });
    assert.ok(content.includes(`Büro: ${TEXT}`) && content.includes(DATE));
    assert.deepEqual(occurrences(parsed), [
        { example: TEXT, location: { kind: 'header' } },
        { example: DATE, location: { kind: 'footer' } }
    ]);
});

test('whether a block control\'s placeholder shows follows each paragraph\'s own table formatting', async () => {
    const NORMAL = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
    const tableStyle = (id, inner) => `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/>${inner}</w:style>`;
    const styles = NORMAL + tableStyle('Gizli', '<w:rPr><w:vanish/></w:rPr>');
    const hiddenTable = cell => '<w:tbl><w:tblPr><w:tblStyle w:val="Gizli"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
        `<w:tr><w:tc>${cell}</w:tc></w:tr></w:tbl>`;
    const { content, parsed } = await convertBody(
        // A table hidden by its style, then a paragraph after it, in the same control: reported at the
        // table's cell, with the paragraph's visible text
        unfilled(hiddenTable(p(r('gizli'))) + p(r(TEXT))) +
        // A control in a hidden table's cell, around a visible table's cell and a paragraph after it,
        // which the hidden table's style hides
        hiddenTable(unfilled(tbl([tr([tc(p(r('Görünür'))), tc(p(r('ikinci')))])]) + p(r('saklı')))),
        { styles });
    assert.ok(content.includes(TEXT) && !content.includes('gizli'));
    assert.deepEqual(occurrences(parsed), [
        { example: TEXT, location: { kind: 'cell', table: 1, row: 1, cell: 1 } },
        { example: 'Görünür ikinci', location: { kind: 'cell', table: 2, row: 1, cell: 1 } }
    ]);
});

test('a placeholder hidden by a cell\'s conditional table format is not reported', async () => {
    const NORMAL = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
    const styles = NORMAL + '<w:style w:type="table" w:styleId="BaslikGizli"><w:name w:val="BaslikGizli"/>' +
        '<w:tblStylePr w:type="firstRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style>';
    const row = cell => `<w:tr><w:tc>${cell}</w:tc></w:tr>`;
    const { content, parsed } = await convertBody(
        '<w:tbl><w:tblPr><w:tblStyle w:val="BaslikGizli"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
        // An empty first paragraph, then placeholder text the first row's format hides
        row(unfilled(p('') + p(r('Başlık yer tutucusu')))) +
        row(unfilled(p('') + p(r(TEXT)))) + '</w:tbl>',
        { styles });
    assert.ok(!content.includes('Başlık yer tutucusu') && content.includes(TEXT));
    assert.deepEqual(occurrences(parsed), [{ example: TEXT, location: { kind: 'cell', table: 1, row: 2, cell: 1 } }]);
});

test('a block control whose first row is a deleted row is reported at its first converted paragraph', async () => {
    const deletedRow = `<w:tr><w:trPr><w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:trPr>${tc(p(r('Silinen')))}${tc(p(r('satır')))}</w:tr>`;
    const { content, parsed } = await convertBody(
        unfilled(tbl([deletedRow, tr([tc(p(r('Ad'))), tc(p(r('Soyad')))])])));
    assert.ok(!content.includes('Silinen') && content.includes('Soyad'));
    assert.deepEqual(occurrences(parsed), [{ example: 'Ad Soyad', location: { kind: 'cell', table: 1, row: 2, cell: 1 } }]);
});

test('a placeholder\'s example is the text it writes: equations as linear text, phonetic guides\' base text in place', async () => {
    const equation = '<m:oMath><m:r><m:t>x+1</m:t></m:r></m:oMath>';
    const guided = '<w:r><w:t xml:space="preserve">önce </w:t>' +
        `<w:ruby><w:rubyPr/><w:rt>${r('かん')}</w:rt><w:rubyBase>${r('漢')}</w:rubyBase></w:ruby>` +
        '<w:t xml:space="preserve"> sonra</w:t></w:r>';
    const { content, parsed } = await convertBody(p(r('Formül: ') + unfilled(equation)) + p(unfilled(guided)) + unfilled(p(guided)));
    assert.ok(content.includes('x+1') && content.includes('önce 漢 sonra'));
    assert.deepEqual(occurrences(parsed), [
        { example: 'x+1', location: { kind: 'paragraph', paragraph: 1 } },
        { example: 'önce 漢 sonra', location: { kind: 'paragraph', paragraph: 2 } },
        { example: 'önce 漢 sonra', location: { kind: 'paragraph', paragraph: 3 } }
    ]);
});

test('a block control whose first paragraph is deleted whole is located at its first paragraph left', async () => {
    const REV = 'w:author="A" w:date="2026-01-01T00:00:00Z"';
    const deletedParagraph = p(`<w:del w:id="2" ${REV}><w:r><w:delText>Silinen</w:delText></w:r></w:del>`,
        `<w:rPr><w:del w:id="5" ${REV}/></w:rPr>`);
    const { content, parsed } = await convertBody(p(r('Giriş')) + unfilled(deletedParagraph + p(r(DATE))) + unfilled(p('') + p(r(TEXT))));
    assert.ok(!content.includes('Silinen') && content.includes(DATE));
    // An empty paragraph that is converted still locates its control
    assert.deepEqual(occurrences(parsed), [
        { example: DATE, location: { kind: 'paragraph', paragraph: 3 } },
        { example: TEXT, location: { kind: 'paragraph', paragraph: 4 } }
    ]);
});
