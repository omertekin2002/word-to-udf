const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf } = require('./helpers');

// Some fields show text that the .docx stores no result for: Word saves them with no separate and no
// result runs (or as a w:fldSimple with no runs). A MACROBUTTON or GOTOBUTTON field is written as the
// display text Word shows, the instruction after its code and first argument, and a MACROBUTTON, a
// template's type-over prompt, is reported as placeholderText. LISTNUM and AUTONUM number their
// paragraph with a number Word never stores, so it is missing in the UDF and reported as fieldNumbering.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const run = (inner, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}${inner}</w:r>`;
const instr = (text, rPr = '') => run(`<w:instrText xml:space="preserve">${text}</w:instrText>`, rPr);
const fldChar = type => run(`<w:fldChar w:fldCharType="${type}"/>`);
/**
 * A complex field with no result: begin, its instruction (strings as w:instrText runs, anything else
 * as given, such as an instruction run with its own formatting), end
 */
const bare = instruction => fldChar('begin') +
    [].concat(instruction).map(part => part.startsWith('<') ? part : instr(part)).join('') + fldChar('end');
/** A complex field with a result: begin, its instruction, separate, the result runs, end */
const field = (instruction, result) => fldChar('begin') +
    [].concat(instruction).map(part => part.startsWith('<') ? part : instr(part)).join('') +
    fldChar('separate') + result + fldChar('end');
const simple = (instruction, result = '') => `<w:fldSimple w:instr="${instruction}">${result}</w:fldSimple>`;
const del = inner => `<w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z">${inner}</w:del>`;
const moveFrom = inner => `<w:moveFrom w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z">${inner}</w:moveFrom>`;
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

const PROMPT = '[Davacı adını yazın]';
const MACROBUTTON = ` MACROBUTTON NoMacro ${PROMPT} `;
const GOTOBUTTON = ' GOTOBUTTON _Ref1 Ek-1 ';
const LISTNUM = ' LISTNUM LegalDefault \\l 1 ';

const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);
const codes = parsed => plain(parsed.findings).map(f => f.code);
const occurrences = (parsed, code) => (finding(parsed, code) || { occurrences: [] }).occurrences;

/** Text of each body paragraph, from the CDATA pool */
const bodyParagraphs = (doc, content) => [...doc.querySelectorAll('elements > paragraph')]
    .map(el => [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join(''));
const elementWithText = (doc, content, text) => {
    const found = [...doc.querySelectorAll('elements content[startOffset]')].filter(el => textOf(el, content) === text);
    assert.equal(found.length, 1, `${JSON.stringify(text)} is held by ${found.length} elements`);
    return found[0];
};

test('the issue\'s reproduction: MACROBUTTON and GOTOBUTTON show their display text, field numbering is reported', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('Davacı: ') + bare(MACROBUTTON)) +
        p(r('Bkz. ') + bare(GOTOBUTTON)) +
        p(bare(LISTNUM) + r(' Davacı haklıdır.')) +
        p(simple(LISTNUM) + r(' Davacı haklıdır.')) +
        p(bare(' AUTONUM ') + r(' Birinci madde.')) +
        p(bare(' AUTONUMLGL ') + r(' İkinci madde.')) +
        p(bare(' AUTONUMOUT ') + r(' Üçüncü madde.')));
    assert.deepEqual(bodyParagraphs(doc, content), [`Davacı: ${PROMPT}`, 'Bkz. Ek-1', ' Davacı haklıdır.', ' Davacı haklıdır.',
        ' Birinci madde.', ' İkinci madde.', ' Üçüncü madde.']);
    assert.deepEqual(codes(parsed), ['placeholderText', 'fieldNumbering']);
    assert.deepEqual(finding(parsed, 'placeholderText'), {
        code: 'placeholderText', count: 1, examples: [PROMPT],
        occurrences: [{ example: PROMPT, location: { kind: 'paragraph', paragraph: 1 } }]
    });
    const numbering = finding(parsed, 'fieldNumbering');
    assert.equal(numbering.count, 5);
    assert.deepEqual(numbering.occurrences, [
        { example: 'Davacı haklıdır.', location: { kind: 'paragraph', paragraph: 3 } },
        { example: 'Davacı haklıdır.', location: { kind: 'paragraph', paragraph: 4 } },
        { example: 'Birinci madde.', location: { kind: 'paragraph', paragraph: 5 } },
        { example: 'İkinci madde.', location: { kind: 'paragraph', paragraph: 6 } },
        { example: 'Üçüncü madde.', location: { kind: 'paragraph', paragraph: 7 } }
    ]);
});

test('the display text takes the formatting of the instruction run it starts in', async () => {
    const { doc, content } = await convertBody(
        p(r('Davacı: ') + bare(instr(MACROBUTTON, '<w:b/><w:sz w:val="28"/>'))) +
        // Split instruction: the code in a plain run, the display text in an italic one
        p(r('Ek: ') + bare([' GOTOBUTTON _Ref1 ', instr('Ek-2 ', '<w:i/>')])) +
        // All Caps on the instruction run shows the display text in capitals, as Word does
        p(r('Ad: ') + bare(instr(' MACROBUTTON NoMacro [ad] ', '<w:caps/>'))));
    assert.deepEqual(bodyParagraphs(doc, content), [`Davacı: ${PROMPT}`, 'Ek: Ek-2', 'Ad: [AD]']);
    const prompt = elementWithText(doc, content, PROMPT);
    assert.equal(prompt.getAttribute('bold'), 'true');
    assert.equal(prompt.getAttribute('size'), '14');
    assert.equal(elementWithText(doc, content, 'Davacı: ').getAttribute('bold'), null);
    assert.equal(elementWithText(doc, content, 'Ek-2').getAttribute('italic'), 'true');
});

test('a simple MACROBUTTON with no runs gives the same text and note, in the formatting a run there would get', async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="Kalin"><w:name w:val="Kalin"/><w:rPr><w:b/></w:rPr></w:style>';
    const { doc, content, parsed } = await convertBody(
        p(r('Davacı: ') + simple(MACROBUTTON)) +
        p(r('Bkz. ') + simple(GOTOBUTTON), '<w:pStyle w:val="Kalin"/>'),
        { styles });
    assert.deepEqual(bodyParagraphs(doc, content), [`Davacı: ${PROMPT}`, 'Bkz. Ek-1']);
    assert.deepEqual(occurrences(parsed, 'placeholderText'), [{ example: PROMPT, location: { kind: 'paragraph', paragraph: 1 } }]);
    assert.equal(finding(parsed, 'placeholderText').count, 1);
    assert.equal(elementWithText(doc, content, 'Ek-1').getAttribute('bold'), 'true');
    assert.equal(elementWithText(doc, content, PROMPT).getAttribute('bold'), null);
});

test('a MACROBUTTON or LISTNUM with a result is written as its result, as before, and not reported', async () => {
    const { doc, content, parsed } = await convertBody(
        p(field(MACROBUTTON, r('düğme'))) +
        p(simple(' MACROBUTTON NoMacro [yazın] ', r('[kayıtlı]'))) +
        p(field(LISTNUM, r('1.')) + r(' Davacı haklıdır.')) +
        p(simple(' AUTONUM ', r('2.')) + r(' İkinci madde.')));
    assert.deepEqual(bodyParagraphs(doc, content), ['düğme', '[kayıtlı]', '1. Davacı haklıdır.', '2. İkinci madde.']);
    assert.deepEqual(codes(parsed), []);
});

test('display text is trimmed, and a field with no display text or of another type adds nothing', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('A') + bare('  MACROBUTTON   NoMacro     boşluklu  metin   ') + r('B')) +
        p(r('C') + bare(' MACROBUTTON NoMacro ') + r('D')) +
        p(r('E') + bare(' MACROBUTTON ') + r('F')) +
        p(r('G') + bare(' MACROBUTTONX NoMacro metin ') + r('H')) +
        p(r('I') + bare(' macrobutton NoMacro küçük ') + r('J')));
    assert.deepEqual(bodyParagraphs(doc, content), ['Aboşluklu  metinB', 'CD', 'EF', 'GH', 'IküçükJ']);
    assert.deepEqual(occurrences(parsed, 'placeholderText').map(o => o.example), ['boşluklu metin', 'küçük']);
});

test('in a table cell, a text box, a footnote and an endnote: written and reported where they are', async () => {
    const { content, parsed } = await convertBody(
        p(r('AÇIKLAMALAR'), '<w:pStyle w:val="Heading1"/>') +
        tbl([p(r('Hücre')), p(r('Davacı: ') + bare(MACROBUTTON) + r(' / ') + bare(GOTOBUTTON)) + p(bare(LISTNUM) + r(' Hücre maddesi.'))]) +
        p(r('Kutulu') + textBox(p(r('Kutu: ') + simple(' MACROBUTTON NoMacro [Kutu] ')) + p(simple(' AUTONUM ') + r(' Kutu maddesi.')))) +
        p(r('Dipnot') + footnoteRef(1)) +
        p(r('Son') + endnoteRef(1)),
        {
            styles: HEADING_STYLE,
            footnotes: { 1: p(r('Not ') + bare(' MACROBUTTON NoMacro [Not] ') + bare(LISTNUM) + r(' devam') + simple(GOTOBUTTON)) },
            endnotes: { 1: p(simple(' AUTONUMLGL ') + r(' Son not ') + simple(' MACROBUTTON NoMacro [Son] ')) }
        });
    assert.ok(content.includes(`Davacı: ${PROMPT} / Ek-1`), content);
    assert.ok(content.includes('Kutu: [Kutu]'), content);
    assert.ok(content.includes(' Kutu maddesi.'), content);
    assert.ok(content.includes('Not [Not] devamEk-1'), content);
    assert.ok(content.includes('Son not [Son]'), content);
    assert.equal(parsed.footnotes[1], 'Not [Not] devamEk-1');
    assert.equal(parsed.endnotes[1], 'Son not [Son]');

    const heading = { heading: 'AÇIKLAMALAR' };
    const cell = row => ({ kind: 'cell', table: 1, row, cell: 2, ...heading });
    const inFootnote = { kind: 'paragraph', paragraph: 3, ...heading, note: { kind: 'footnote' } };
    const inEndnote = { kind: 'paragraph', paragraph: 4, ...heading, note: { kind: 'endnote' } };
    // A note's findings are recorded at its reference as the body is parsed; the body's fields once
    // the whole body is parsed, as fieldResults are
    assert.deepEqual(occurrences(parsed, 'placeholderText'), [
        { example: '[Not]', location: inFootnote },
        { example: '[Son]', location: inEndnote },
        { example: PROMPT, location: cell(1) },
        { example: '[Kutu]', location: { kind: 'paragraph', paragraph: 2, ...heading } }
    ]);
    assert.deepEqual(occurrences(parsed, 'fieldNumbering'), [
        { example: 'Not [Not] devamEk-1', location: inFootnote },
        { example: 'Son not [Son]', location: inEndnote },
        { example: 'Hücre maddesi.', location: cell(1) },
        { example: 'Kutu maddesi.', location: { kind: 'paragraph', paragraph: 2, ...heading } }
    ]);
});

test('a footnote\'s fields are reported once per reference to the note', async () => {
    const { parsed } = await convertBody(p(r('Bir') + footnoteRef(1)) + p(r('İki') + footnoteRef(1)),
        { footnotes: { 1: p(bare(MACROBUTTON) + bare(' AUTONUM ') + r(' Not')) } });
    const at = paragraph => ({ kind: 'paragraph', paragraph, note: { kind: 'footnote' } });
    assert.deepEqual(occurrences(parsed, 'placeholderText'), [{ example: PROMPT, location: at(1) }, { example: PROMPT, location: at(2) }]);
    assert.deepEqual(occurrences(parsed, 'fieldNumbering').map(o => o.location), [at(1), at(2)]);
});

test('in the header and footer the fields are written and reported there, as in the body', async () => {
    const parts = [
        { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p(r('Başlık ') + bare(MACROBUTTON) + simple(GOTOBUTTON)) },
        { name: 'footer1.xml', root: 'ftr', type: 'footer', id: 'rIdFooter1', inner: p(bare(LISTNUM) + simple(' MACROBUTTON NoMacro [Alt] ') + r(' Alt')) }
    ];
    const sectPr = '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:footerReference w:type="default" r:id="rIdFooter1"/>';
    const { content, parsed } = await convertBody(p(r('Gövde')), { parts, sectPr });
    assert.equal(content, `Başlık ${PROMPT}Ek-1Gövde[Alt] Alt`);
    assert.deepEqual(occurrences(parsed, 'placeholderText').map(o => o.location), [{ kind: 'header' }, { kind: 'footer' }]);
    assert.deepEqual(occurrences(parsed, 'fieldNumbering').map(o => o.location), [{ kind: 'footer' }]);
    assert.ok(!codes(parsed).includes('headersFooters'));
});

test('deleted, moved-away and instruction-nested fields are neither written nor reported', async () => {
    // A MACROBUTTON in an IF field's instruction: Word shows only the IF field's result
    const nested = field([' IF 1 = 1 "', bare(MACROBUTTON), '" "', bare(LISTNUM), '" '], r('Evet'));
    const nestedSimple = field([' IF 1 = 1 "', `<w:r><w:t xml:space="preserve"></w:t></w:r>`, '" "x" '], r('Seçim')).replace(
        '<w:r><w:t xml:space="preserve"></w:t></w:r>', simple(' MACROBUTTON NoMacro [iç] ') + simple(' AUTONUM '));
    const { doc, content, parsed } = await convertBody(
        p(r('Silinen: ') + del(bare(MACROBUTTON) + bare(LISTNUM)) + r('son')) +
        p(r('Taşınan: ') + moveFrom(bare(GOTOBUTTON) + simple(' MACROBUTTON NoMacro [taşınan] ') + simple(' AUTONUM ')) + r('son')) +
        p(r('İç: ') + nested) +
        p(r('İç basit: ') + nestedSimple));
    assert.deepEqual(bodyParagraphs(doc, content), ['Silinen: son', 'Taşınan: son', 'İç: Evet', 'İç basit: Seçim']);
    assert.deepEqual(codes(parsed), ['trackedChanges']);
});

test('a field in a branch of mc:AlternateContent that isn\'t read is neither written nor reported', async () => {
    const alternate = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
        `<mc:Choice Requires="w14">${bare(' MACROBUTTON NoMacro [seçim] ')}${bare(' AUTONUM ')}</mc:Choice>` +
        `<mc:Fallback>${r('Seçilen ')}${bare(GOTOBUTTON)}</mc:Fallback></mc:AlternateContent>`;
    const { doc, content, parsed } = await convertBody(p(r('Önce ') + alternate));
    assert.deepEqual(bodyParagraphs(doc, content), ['Önce Seçilen Ek-1']);
    assert.deepEqual(codes(parsed), []);
});

test('a hidden instruction shows nothing: the display text is hidden text, not a prompt', async () => {
    const { doc, content, parsed } = await convertBody(p(r('Davacı: ') + bare(instr(MACROBUTTON, '<w:vanish/>')) + r('son')));
    assert.deepEqual(bodyParagraphs(doc, content), ['Davacı: son']);
    assert.deepEqual(codes(parsed), ['hiddenText']);
});

test('the end in a run after more instruction text: the display text still comes before the end', async () => {
    const t = text => `<w:t xml:space="preserve">${text}</w:t>`;
    const c = type => `<w:fldChar w:fldCharType="${type}"/>`;
    const i = text => `<w:instrText xml:space="preserve">${text}</w:instrText>`;
    // One run holding the whole field and the text around it
    const oneRun = run(t('Önce ') + c('begin') + i(MACROBUTTON) + c('end') + t(' sonra'), '<w:b/>');
    // The instruction's last part and the end in a run of their own, after the display text's run
    const split = fldChar('begin') + instr(' MACROBUTTON NoMacro ') + instr('[İki ', '<w:i/>') + run(i('parça]') + c('end') + t(' kuyruk'));
    const { doc, content, parsed } = await convertBody(p(oneRun) + p(split));
    assert.deepEqual(bodyParagraphs(doc, content), [`Önce ${PROMPT} sonra`, '[İki parça] kuyruk']);
    assert.equal(elementWithText(doc, content, PROMPT).getAttribute('bold'), 'true');
    assert.equal(elementWithText(doc, content, '[İki parça]').getAttribute('italic'), 'true');
    assert.equal(elementWithText(doc, content, ' kuyruk').getAttribute('italic'), null);
    assert.deepEqual(occurrences(parsed, 'placeholderText').map(o => o.example), [PROMPT, '[İki parça]']);
});

test('a MACROBUTTON with a field nested in its instruction is left out, as before, not written without it', async () => {
    // Word shows "[Ali]": the nested REF's result is part of the display text, which isn't read
    const { doc, content, parsed } = await convertBody(
        p(r('X ') + bare([' MACROBUTTON NoMacro [', field(' REF ad ', r('Ali')), '] ']) + r('Y')) +
        p(r('Z ') + bare([' GOTOBUTTON _Ref1 ', simple(' REF ek ', r('Ek-3'))]) + r('W')));
    assert.deepEqual(bodyParagraphs(doc, content), ['X Y', 'Z W']);
    assert.deepEqual(codes(parsed), []);
});

test('a numbering field whose code is hidden isn\'t reported: Word hides its number too', async () => {
    const hiddenCode = fldChar('begin').replace('<w:r>', '<w:r><w:rPr><w:vanish/></w:rPr>') +
        instr(' AUTONUM ', '<w:vanish/>') + fldChar('end').replace('<w:r>', '<w:r><w:rPr><w:vanish/></w:rPr>');
    const { doc, content, parsed } = await convertBody(p(hiddenCode + r(' Gizli madde.')) + p(bare(' AUTONUM ') + r(' Açık madde.')));
    assert.deepEqual(bodyParagraphs(doc, content), [' Gizli madde.', ' Açık madde.']);
    assert.deepEqual(occurrences(parsed, 'fieldNumbering'), [{ example: 'Açık madde.', location: { kind: 'paragraph', paragraph: 2 } }]);
});
