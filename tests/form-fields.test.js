const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

// Legacy form fields (w:fldChar begin holding w:ffData). Word draws a check box and a drop-down's
// selected entry itself, so they are written as ☒/☐ and the entry's text; a text field keeps its
// result. Each is reported as a formFields conversion note: it is no longer fillable.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const run = (inner, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}${inner}</w:r>`;
const instr = text => run(`<w:instrText xml:space="preserve">${text}</w:instrText>`);
const fldChar = type => run(`<w:fldChar w:fldCharType="${type}"/>`);
/** A legacy form field: begin (holding this w:ffData content), its instruction, separate, the result runs, end */
const formField = (code, ffData, result = '', rPr = '') =>
    run(`<w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Alan"/><w:enabled/>${ffData}</w:ffData></w:fldChar>`, rPr) +
    instr(` ${code} `) + fldChar('separate') + result + fldChar('end');
const checkBox = (state = '', rPr = '', result = '') => formField('FORMCHECKBOX', `<w:checkBox><w:sizeAuto/>${state}</w:checkBox>`, result, rPr);
const dropDown = (inner, rPr = '', result = '') => formField('FORMDROPDOWN', `<w:ddList>${inner}</w:ddList>`, result, rPr);
const entries = '<w:listEntry w:val="Birinci"/><w:listEntry w:val="İkinci"/>';
const textInput = result => formField('FORMTEXT', '<w:textInput/>', result);
/** Any other complex field */
const field = (instruction, result) => fldChar('begin') + instr(instruction) + fldChar('separate') + result + fldChar('end');
const tbl = cells => '<w:tbl><w:tblGrid>' + cells.map(() => '<w:gridCol w:w="4000"/>').join('') + '</w:tblGrid>' +
    `<w:tr>${cells.map(inner => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`).join('')}</w:tr></w:tbl>`;
const textBox = inner => '<w:r><w:drawing><wp:anchor><wp:extent cx="914400" cy="914400"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    `<wps:wsp><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp>` +
    '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
const footnoteRef = id => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const HEADING_STYLE = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>' +
    '<w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>';

// The parser runs in its own realm; copy its values into this one so deepEqual can compare them
const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);
const codes = parsed => plain(parsed.findings).map(f => f.code);

/** Text of each body paragraph, from the CDATA pool */
const bodyParagraphs = (doc, content) => [...doc.querySelectorAll('elements > paragraph')]
    .map(el => [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join(''));

/** The content element holding exactly this text */
const elementWithText = (doc, content, text) => {
    const found = [...doc.querySelectorAll('elements content[startOffset]')].filter(el => textOf(el, content) === text);
    assert.equal(found.length, 1, `${JSON.stringify(text)} is held by ${found.length} elements`);
    return found[0];
};

test('the issue\'s reproduction: check boxes, a drop-down and a text field are written as their values and reported', async () => {
    const { doc, content, parsed } = await convertBody(
        p(checkBox('<w:default w:val="1"/>') + r(' Kabul ediyorum')) +
        p(checkBox('<w:checked/>') + r(' Evet')) +
        p(r('Tür: ') + dropDown(`<w:result w:val="1"/>${entries}`)) +
        p(r('Ad: ') + textInput(r('Ali Veli'))));

    assert.deepEqual(bodyParagraphs(doc, content), ['☒ Kabul ediyorum', '☒ Evet', 'Tür: İkinci', 'Ad: Ali Veli']);
    assert.deepEqual(findingSummaries(parsed.findings), [
        { code: 'formFields', count: 4, examples: ['FORMCHECKBOX → ☒', 'FORMDROPDOWN → İkinci', 'FORMTEXT → Ali Veli'] }
    ]);
    assert.deepEqual(finding(parsed, 'formFields').occurrences, [
        { example: 'FORMCHECKBOX → ☒', location: { kind: 'paragraph', paragraph: 1 } },
        { example: 'FORMCHECKBOX → ☒', location: { kind: 'paragraph', paragraph: 2 } },
        { example: 'FORMDROPDOWN → İkinci', location: { kind: 'paragraph', paragraph: 3 } },
        { example: 'FORMTEXT → Ali Veli', location: { kind: 'paragraph', paragraph: 4 } }
    ]);
});

test('a check box is ☐ unless w:checked, or else w:default, is on', async () => {
    const { doc, content, parsed } = await convertBody(
        p(checkBox() + r(' Kabul ediyorum')) +
        p(checkBox('<w:default w:val="0"/>') + r(' Hayır')) +
        p(checkBox('<w:default w:val="1"/><w:checked w:val="0"/>') + r(' Geri alındı')) +
        p(checkBox('<w:default w:val="0"/><w:checked w:val="true"/>') + r(' İşaretlendi')) +
        p(checkBox('<w:checked w:val="off"/>') + r(' Kapalı')) +
        p(checkBox('<w:default/>') + r(' Varsayılan')));

    assert.deepEqual(bodyParagraphs(doc, content),
        ['☐ Kabul ediyorum', '☐ Hayır', '☐ Geri alındı', '☒ İşaretlendi', '☐ Kapalı', '☒ Varsayılan']);
    assert.deepEqual(finding(parsed, 'formFields').examples, ['FORMCHECKBOX → ☐', 'FORMCHECKBOX → ☒']);
    assert.equal(finding(parsed, 'formFields').count, 6);
});

test('"☐ Evet ☐ Hayır": two check boxes in one paragraph each stand where their field is', async () => {
    const { doc, content } = await convertBody(p(checkBox() + r(' Evet ') + checkBox('<w:checked/>') + r(' Hayır')));
    assert.deepEqual(bodyParagraphs(doc, content), ['☐ Evet ☒ Hayır']);
});

test('the check box glyph takes the begin run\'s formatting, and All Caps doesn\'t change it', async () => {
    const { doc, content } = await convertBody(
        p(checkBox('<w:checked/>', '<w:b/><w:sz w:val="32"/>') + r(' kabul', '<w:caps/>')) +
        p(checkBox('', '<w:caps/><w:i/>') + r(' Hayır')));

    assert.deepEqual(bodyParagraphs(doc, content), ['☒ KABUL', '☐ Hayır']);
    const checked = elementWithText(doc, content, '☒');
    assert.equal(checked.getAttribute('bold'), 'true');
    assert.equal(checked.getAttribute('size'), '16');
    const unchecked = elementWithText(doc, content, '☐');
    assert.equal(unchecked.getAttribute('italic'), 'true');
    assert.equal(unchecked.getAttribute('bold'), null);
});

test('a drop-down shows w:result, else w:default, else its first entry; out of range or no entries shows nothing', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('A: ') + dropDown(`<w:result w:val="1"/><w:default w:val="0"/>${entries}`)) +
        p(r('B: ') + dropDown(`<w:default w:val="1"/>${entries}`)) +
        p(r('C: ') + dropDown(entries)) +
        p(r('D: ') + dropDown(`<w:result w:val="5"/>${entries}`)) +
        p(r('E: ') + dropDown('<w:result w:val="0"/>')) +
        p(r('F: ') + dropDown(`<w:result w:val="-1"/>${entries}`)) +
        p(r('G: ') + dropDown(`<w:result w:val="x"/>${entries}`)));

    assert.deepEqual(bodyParagraphs(doc, content), ['A: İkinci', 'B: İkinci', 'C: Birinci', 'D: ', 'E: ', 'F: ', 'G: ']);
    // Up to five occurrences are listed (see addFinding)
    assert.deepEqual(finding(parsed, 'formFields').occurrences.map(o => o.example), ['FORMDROPDOWN → İkinci', 'FORMDROPDOWN → İkinci',
        'FORMDROPDOWN → Birinci', 'FORMDROPDOWN', 'FORMDROPDOWN']);
    // The entry is document text: All Caps shows it in capitals, the example keeps it as entered
    const caps = await convertBody(p(dropDown('<w:listEntry w:val="tür"/>', '<w:caps/>')));
    assert.deepEqual(bodyParagraphs(caps.doc, caps.content), ['TÜR']);
    assert.deepEqual(finding(caps.parsed, 'formFields').examples, ['FORMDROPDOWN → tür']);
    assert.equal(finding(parsed, 'formFields').count, 7);
});

test('a check box or drop-down that already holds its value in result runs is written once', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('Tür: ') + dropDown(`<w:result w:val="1"/>${entries}`, '', r('İkinci'))) +
        p(checkBox('<w:checked/>', '', r('☒')) + r(' Evet')) +
        // A blank result still gets the drawn value
        p(checkBox('<w:checked/>', '', r(' ')) + r('Hayır')));
    assert.deepEqual(bodyParagraphs(doc, content), ['Tür: İkinci', '☒ Evet', '☒ Hayır']);
    assert.deepEqual(finding(parsed, 'formFields').examples, ['FORMDROPDOWN → İkinci', 'FORMCHECKBOX → ☒']);
});

test('a result held as a symbol counts as the field\'s value; a field that never ends has no result', async () => {
    const wingdingsX = '<w:r><w:sym w:font="Wingdings" w:char="F078"/></w:r>';
    const symbol = await convertBody(p(checkBox('<w:checked/>', '', wingdingsX) + r(' Evet')));
    assert.deepEqual(bodyParagraphs(symbol.doc, symbol.content), ['☒ Evet']);
    assert.deepEqual(finding(symbol.parsed, 'formFields').examples, ['FORMCHECKBOX → ☒']);

    // Begin and separate with no end: the glyph is written, and the text after it isn't its result
    const unended = run('<w:fldChar w:fldCharType="begin"><w:ffData><w:checkBox><w:checked/></w:checkBox></w:ffData></w:fldChar>') +
        instr(' FORMCHECKBOX ') + fldChar('separate');
    const { doc, content, parsed } = await convertBody(p(unended + r(' Evet')) + p(r('Sonraki paragraf')));
    assert.deepEqual(bodyParagraphs(doc, content), ['☒ Evet', 'Sonraki paragraf']);
    assert.deepEqual(finding(parsed, 'formFields').examples, ['FORMCHECKBOX → ☒']);
});

test('many form fields that never end convert in time proportional to the document', async () => {
    const unended = run('<w:fldChar w:fldCharType="begin"><w:ffData><w:checkBox/></w:ffData></w:fldChar>') +
        instr(' FORMCHECKBOX ') + fldChar('separate');
    const started = Date.now();
    const { content, parsed } = await convertBody(Array.from({ length: 3000 }, () => p(unended + r(' Evet'))).join(''));
    assert.equal(content.split('☐ Evet').length - 1, 3000);
    assert.equal(finding(parsed, 'formFields').count, 3000);
    // Quadratic walks took about a minute here; linear work is a few seconds even on a slow runner
    assert.ok(Date.now() - started < 20000, `took ${Date.now() - started} ms`);
});

test('a form field in an endnote is written and reported at the reference', async () => {
    const { content, parsed } = await convertBody(p(r('Son') + '<w:r><w:endnoteReference w:id="1"/></w:r>'),
        { endnotes: { 1: p(r('Tür: ') + dropDown(`<w:result w:val="1"/>${entries}`)) } });
    assert.ok(content.includes('Tür: İkinci'));
    assert.deepEqual(finding(parsed, 'formFields').occurrences,
        [{ example: 'FORMDROPDOWN → İkinci', location: { kind: 'paragraph', paragraph: 1, note: { kind: 'endnote' } } }]);
});

test('a text field still writes its result, a run split over several runs included', async () => {
    const plainField = await convertBody(p(r('Ad: ') + field(' REF Ad ', r('Ali Veli'))));
    const { doc, content, xml, parsed } = await convertBody(p(r('Ad: ') + textInput(r('Ali Veli'))));
    assert.deepEqual(bodyParagraphs(doc, content), ['Ad: Ali Veli']);
    // The same .udf as for any other field with that result
    assert.equal(xml, plainField.xml);
    assert.equal(finding(plainField.parsed, 'formFields'), undefined);

    const split = await convertBody(p(textInput(r('Ali ', '<w:b/>') + r('Veli')) + r(' Kaya')));
    assert.deepEqual(bodyParagraphs(split.doc, split.content), ['Ali Veli Kaya']);
    assert.deepEqual(finding(split.parsed, 'formFields').examples, ['FORMTEXT → Ali Veli']);

    // An empty text field gives its code alone
    const empty = await convertBody(p(r('Ad: ') + textInput('')));
    assert.deepEqual(finding(empty.parsed, 'formFields').examples, ['FORMTEXT']);
    assert.equal(finding(parsed, 'formFields').count, 1);
});

test('form fields in a table cell, a text box and a footnote are reported with their locations', async () => {
    const { content, parsed } = await convertBody(
        p(r('TALEP'), '<w:pStyle w:val="Heading1"/>') +
        tbl([p(r('Seçim')), p(checkBox('<w:checked/>') + r(' Kabul'))]) +
        p(r('Kutulu') + textBox(p(r('Tür: ') + dropDown(`<w:result w:val="1"/>${entries}`)))) +
        p(r('Dipnot') + footnoteRef(1)),
        { styles: HEADING_STYLE, footnotes: { 1: p(r('Onay: ') + checkBox() + r(' Evet ') + textInput(r('Ali'))) } });

    assert.ok(content.includes('☒ Kabul'));
    assert.ok(content.includes('Tür: İkinci'));
    assert.ok(content.includes('Onay: ☐ Evet Ali'));
    const at = example => finding(parsed, 'formFields').occurrences.filter(o => o.example === example).map(o => o.location);
    assert.deepEqual(at('FORMCHECKBOX → ☒'), [{ kind: 'cell', table: 1, row: 1, cell: 2, heading: 'TALEP' }]);
    assert.deepEqual(at('FORMDROPDOWN → İkinci'), [{ kind: 'paragraph', paragraph: 2, heading: 'TALEP' }]);
    assert.deepEqual(at('FORMCHECKBOX → ☐'), [{ kind: 'paragraph', paragraph: 3, heading: 'TALEP', note: { kind: 'footnote' } }]);
    assert.deepEqual(at('FORMTEXT → Ali'), [{ kind: 'paragraph', paragraph: 3, heading: 'TALEP', note: { kind: 'footnote' } }]);
    assert.equal(finding(parsed, 'formFields').count, 4);
});

test('a form field in a footnote is reported once per reference to the note', async () => {
    const { parsed } = await convertBody(p(r('Bir') + footnoteRef(1)) + p(r('İki') + footnoteRef(1)),
        { footnotes: { 1: p(checkBox('<w:checked/>') + r(' Evet')) } });
    assert.deepEqual(finding(parsed, 'formFields').occurrences.map(o => o.location),
        [{ kind: 'paragraph', paragraph: 1, note: { kind: 'footnote' } }, { kind: 'paragraph', paragraph: 2, note: { kind: 'footnote' } }]);
});

test('a hidden form field writes nothing and is reported as hiddenText only', async () => {
    const { doc, content, parsed } = await convertBody(
        p(checkBox('<w:checked/>', '<w:vanish/>') + r(' Evet')) +
        p(r('Tür: ') + dropDown(`<w:result w:val="1"/>${entries}`, '<w:vanish/>')) +
        p(r('Dipnot') + footnoteRef(1)),
        { footnotes: { 1: p(r('Not ') + checkBox('', '<w:vanish/>')) } });

    // The footnote is written after the body, under a separator line
    assert.deepEqual(bodyParagraphs(doc, content).filter(text => text.trim() !== '' && !text.startsWith('─')),
        [' Evet', 'Tür: ', 'Dipnot1', '1. Not ']);
    assert.ok(!content.includes('☒') && !content.includes('☐') && !content.includes('İkinci'));
    assert.deepEqual(codes(parsed), ['hiddenText', 'notesMoved']);
    assert.deepEqual(finding(parsed, 'hiddenText').examples, ['☒', 'İkinci', '☐']);
});

test('form fields in deleted or moved-away runs are neither written nor reported', async () => {
    const del = inner => `<w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z">${inner}</w:del>`;
    const moveFrom = inner => `<w:moveFrom w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z">${inner}</w:moveFrom>`;
    const { doc, content, parsed } = await convertBody(
        p(del(checkBox('<w:checked/>')) + r(' Evet')) + p(moveFrom(dropDown(entries)) + r(' Tür')));
    assert.deepEqual(bodyParagraphs(doc, content), [' Evet', ' Tür']);
    assert.equal(finding(parsed, 'formFields'), undefined);
});

test('without form fields there is no formFields note, and other fields are unchanged', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('Tarih: ') + field(' DATE \\@ "dd.MM.yyyy" ', r('30.11.2026'))) +
        p(r('Bkz. ') + field(' REF Karar \\h ', r('karar'))) +
        p(r('Site: ') + field(' HYPERLINK "https://example.org" ', r('https://example.org'))) +
        // A field whose begin holds w:ffData with none of the three kinds isn't a form field
        p(run('<w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="X"/></w:ffData></w:fldChar>') +
            instr(' MACROBUTTON X ') + fldChar('separate') + r('düğme') + fldChar('end')));
    assert.deepEqual(bodyParagraphs(doc, content), ['Tarih: 30.11.2026', 'Bkz. karar', 'Site: https://example.org', 'düğme']);
    assert.equal(finding(parsed, 'formFields'), undefined);
});

test('headers and footers keep form fields with their value and report them there', async () => {
    const parts = [
        { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p(r('Onay ') + checkBox('<w:checked/>') + r(' Evet')) },
        { name: 'footer1.xml', root: 'ftr', type: 'footer', id: 'rIdFooter1', inner: p(r('Ad: ') + textInput(r('Ali'))) }
    ];
    const sectPr = '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:footerReference w:type="default" r:id="rIdFooter1"/>';
    const { content, parsed } = await convertBody(p(r('Gövde')), { parts, sectPr });
    assert.ok(content.startsWith('Onay ☒ Evet'));
    assert.ok(content.endsWith('Ad: Ali'));
    assert.deepEqual(codes(parsed), ['formFields']);
    assert.deepEqual(plain(finding(parsed, 'formFields').occurrences).map(o => o.location), [{ kind: 'header' }, { kind: 'footer' }]);
});
