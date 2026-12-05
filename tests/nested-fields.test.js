const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody } = require('./helpers');

// A field can hold other fields in its instruction, between its w:fldChar begin and its separate:
// { IF { MERGEFIELD Cinsiyet } = "E" "{ REF Bay }" "{ REF Bayan }" }. Word evaluates them as part of
// the instruction and shows only the outer field's result, so their result text isn't written, and
// they aren't reported as fields the document shows. Fields nested in a field's result are written
// and reported as before (see field-results.test.js and hyperlinks.test.js).

const p = runs => `<w:p>${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const run = inner => `<w:r>${inner}</w:r>`;
const instr = text => run(`<w:instrText xml:space="preserve">${text}</w:instrText>`);
const fldChar = (type, inner = '') => run(`<w:fldChar w:fldCharType="${type}">${inner}</w:fldChar>`);
/**
 * A complex field: begin, its instruction (strings as w:instrText runs, anything else as given,
 * such as a nested field), separate, the result runs, end
 */
const field = (instruction, result) => fldChar('begin') +
    [].concat(instruction).map(part => part.startsWith('<') ? part : instr(part)).join('') +
    fldChar('separate') + result + fldChar('end');
const tbl = cells => '<w:tbl><w:tblGrid>' + cells.map(() => '<w:gridCol w:w="4000"/>').join('') + '</w:tblGrid>' +
    `<w:tr>${cells.map(inner => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`).join('')}</w:tr></w:tbl>`;
const footnoteRef = id => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;

// The issue's examples: Word shows "Sayın Bayan" and "2"
const IF_FIELD = field([' IF ', field(' MERGEFIELD Cinsiyet ', r('K')), ' = "E" "', field(' REF Bay ', r('Sayın Bay')),
    '" "', field(' REF Bayan ', r('Sayın Bayan')), '" '], r('Sayın Bayan'));
const FORMULA_FIELD = field([' = ', field(' PAGE ', r('3')), ' - 1 '], r('2'));

const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);
const examples = (parsed, code = 'fieldResults') => (finding(parsed, code) || { occurrences: [] }).occurrences.map(o => o.example);

test('an IF field\'s nested fields aren\'t written: in the body, a table cell and a footnote', async () => {
    const { content, parsed } = await convertBody(
        p(r('Önce ') + IF_FIELD + r(' sonra')) +
        tbl([p(r('Hücre')), p(r('Önce ') + IF_FIELD + r(' sonra'))]) +
        p(r('Dipnot') + footnoteRef(1)),
        { footnotes: { 1: p(r('Önce ') + IF_FIELD + r(' sonra')) } });
    assert.equal(content.split('Önce Sayın Bayan sonra').length - 1, 3, content);
    assert.ok(!content.includes('Sayın BaySayın'), content);
    assert.ok(!content.includes('KSayın'), content);
    assert.equal(parsed.footnotes[1], 'Önce Sayın Bayan sonra');
    // MERGEFIELD and IF aren't fields Word recalculates on its own; the nested REFs aren't shown
    assert.deepEqual(examples(parsed), []);
});

test('a formula holding a PAGE field is written as its own result, and PAGE isn\'t listed', async () => {
    const { content, parsed } = await convertBody(p(r('Sayfa ') + FORMULA_FIELD));
    assert.ok(content.includes('Sayfa 2'), content);
    assert.ok(!content.includes('32'), content);
    assert.deepEqual(examples(parsed), []);
});

test('fields nested two deep in instructions show only the outermost result', async () => {
    const inner = field([' IF ', field(' MERGEFIELD A ', r('x')), ' = "x" "', field(' REF Bir ', r('Bir')), '" "',
        field(' REF Iki ', r('İki')), '" '], r('Bir'));
    const { content, parsed } = await convertBody(p(r('Yanıt: ') + field([' IF ', inner, ' = "Bir" "Evet" "Hayır" '], r('Evet')) + r('.')));
    assert.ok(content.includes('Yanıt: Evet.'), content);
    assert.ok(!/Bir|İki|x/.test(content.replace('Yanıt: Evet.', '')), content);
    assert.deepEqual(examples(parsed), []);
});

test('a field nested in an instruction inside a reported field\'s result: the outer result is written without it', async () => {
    // A PAGEREF whose result holds a formula field: Word shows the PAGEREF's result, "2"
    const { content, parsed } = await convertBody(p(r('bkz. s. ') + field(' PAGEREF _Ref1 \\h ', FORMULA_FIELD)));
    assert.ok(content.includes('bkz. s. 2'), content);
    assert.deepEqual(examples(parsed), ['PAGEREF → 2']);
});

test('text around a field in one run is kept, and nested fields in the same run are left out', async () => {
    const t = text => `<w:t xml:space="preserve">${text}</w:t>`;
    const c = type => `<w:fldChar w:fldCharType="${type}"/>`;
    const i = text => `<w:instrText xml:space="preserve">${text}</w:instrText>`;
    const oneRun = run(t('Önce ') + c('begin') + i(' = ') + c('begin') + i(' PAGE ') + c('separate') + t('3') + c('end') +
        i(' - 1 ') + c('separate') + t('2') + c('end') + t(' sonra'));
    const { content } = await convertBody(p(oneRun));
    assert.ok(content.includes('Önce 2 sonra'), content);
});

test('tabs, breaks, symbols and form fields in an instruction are left out', async () => {
    const box = fldChar('begin', '<w:ffData><w:name w:val="Onay"/><w:checkBox><w:sizeAuto/><w:checked/></w:checkBox></w:ffData>') +
        instr(' FORMCHECKBOX ') + fldChar('end');
    const { content, parsed } = await convertBody(p(r('A') + field([' IF ', box, run('<w:tab/><w:br/><w:sym w:font="Wingdings" w:char="F0FC"/>'),
        r('gizli'), ' = 1 "B" "C" '], r('B')) + r('D')));
    assert.ok(content.includes('ABD'), content);
    assert.ok(!content.includes('gizli'), content);
    assert.equal(finding(parsed, 'formFields'), undefined);
    assert.equal(finding(parsed, 'symbols'), undefined);
});

test('a link field nested in an instruction isn\'t listed under hyperlinks', async () => {
    const link = field(' HYPERLINK "https://example.org/karar" ', r('Yargıtay kararı'));
    const { content, parsed } = await convertBody(p(r('Bkz. ') + field([' IF 1 = 1 "', link, '" "yok" '], r('Karar'))));
    assert.ok(content.includes('Bkz. Karar'), content);
    assert.ok(!content.includes('Yargıtay'), content);
    assert.equal(finding(parsed, 'hyperlinks'), undefined);
});

test('a field that never ends doesn\'t swallow the rest of the document: its text is written as before', async () => {
    const { content, parsed } = await convertBody(
        p(r('Önce ') + fldChar('begin') + instr(' IF ') + field(' REF Bay ', r('Sayın Bay')) + instr(' = "E" ') + r(' devam')) +
        p(r('Sonraki paragraf')));
    assert.ok(content.includes('Önce Sayın Bay devam'), content);
    assert.ok(content.includes('Sonraki paragraf'), content);
    assert.deepEqual(examples(parsed), ['REF → Sayın Bay']);
});

test('a hidden run in an instruction isn\'t reported as hidden text', async () => {
    const { content, parsed } = await convertBody(p(r('Önce ') + field([' IF ', r('gizli', '<w:vanish/>'), ' = 1 "B" "C" '], r('B')) + r(' sonra')));
    assert.ok(content.includes('Önce B sonra'), content);
    assert.equal(finding(parsed, 'hiddenText'), undefined);
});

test('many fields that never end, each begun in the last one\'s instruction, convert in time proportional to the document', async () => {
    const unended = fldChar('begin') + instr(' IF ') + r(' Evet');
    const started = Date.now();
    const { content } = await convertBody(Array.from({ length: 3000 }, () => p(unended)).join(''));
    // Nothing ends, so nothing is left out
    assert.equal(content.split(' Evet').length - 1, 3000);
    assert.ok(Date.now() - started < 20000, `took ${Date.now() - started} ms`);
});

test('a field whose runs are written twice in mc:AlternateContent counts once: its result is written', async () => {
    const alternate = inner => '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
        `<mc:Choice Requires="w14">${inner}</mc:Choice><mc:Fallback>${inner}</mc:Fallback></mc:AlternateContent>`;
    const { content, parsed } = await convertBody(p(r('Sayfa ') + alternate(fldChar('begin')) + instr(' PAGE ') + fldChar('separate') +
        r('4') + alternate(fldChar('end')) + r(' / ') + field([' = ', alternate(field(' PAGE ', r('4'))), ' + 1 '], r('5'))));
    assert.ok(content.includes('Sayfa 4 / 5'), content);
    assert.deepEqual(examples(parsed), ['PAGE → 4']);
});

test('a text box anchored in an instruction isn\'t written', async () => {
    const textBox = inner => '<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
        '<mc:Choice Requires="wps"><w:drawing><wp:anchor><wp:extent cx="914400" cy="914400"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
        `<wps:wsp><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp>` +
        '</a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>' +
        `<mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback>` +
        '</mc:AlternateContent></w:r>';
    const { content } = await convertBody(p(r('Önce ') + field([' IF 1 = 2 "', textBox(p(r('Kutudaki metin'))), '" "B" '], r('B')) + r(' sonra')));
    assert.ok(content.includes('Önce B sonra'), content);
    assert.ok(!content.includes('Kutudaki'), content);
});

test('a hidden picture in mc:AlternateContent, outside any field, is still reported as hidden text', async () => {
    const hiddenPicture = '<w:r><w:rPr><w:vanish/></w:rPr>' +
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps">' +
        '<w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/></wp:inline></w:drawing></mc:Choice></mc:AlternateContent></w:r>';
    const { parsed } = await convertBody(p(r('Metin') + hiddenPicture));
    assert.equal(finding(parsed, 'hiddenText').count, 1);
});

test('a field in a text box that never ends doesn\'t end the field the text box is anchored in', async () => {
    const textBox = inner => '<w:r><w:drawing><wp:anchor><wp:extent cx="914400" cy="914400"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
        `<wps:wsp><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp>` +
        '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
    // The text box holds an IF whose end never comes; the REF's end mustn't end it
    const unended = p(r('Kutu ') + fldChar('begin') + instr(' IF ') + r('kutudaki'));
    const { content } = await convertBody(p(r('bkz. ') + field(' REF _Ref1 ', r('Madde ') + textBox(unended) + r('3')) + r(' sonra')));
    assert.ok(content.includes('bkz. Madde 3 sonra'), content);
    assert.ok(content.includes('Kutu kutudaki'), content);
});

test('an IF field in a text box shows only its result', async () => {
    const textBox = inner => '<w:r><w:drawing><wp:anchor><wp:extent cx="914400" cy="914400"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
        `<wps:wsp><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp>` +
        '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
    const { content, parsed } = await convertBody(p(r('Kutulu') + textBox(p(r('Önce ') + IF_FIELD + r(' sonra')))));
    assert.ok(content.includes('Önce Sayın Bayan sonra'), content);
    assert.deepEqual(examples(parsed), []);
});

test('in a field that never ends, a nested field that ends still leaves out its own instruction', async () => {
    const { content } = await convertBody(p(r('Önce ') + fldChar('begin') + instr(' IF ') +
        field([' REF ', field(' MERGEFIELD X ', r('x'))], r('Sayın')) + r(' devam')));
    assert.ok(content.includes('Önce Sayın devam'), content);
});

test('an IF field in a text box in a footnote: the note\'s text has only its result', async () => {
    const textBox = inner => '<w:r><w:drawing><wp:anchor><wp:extent cx="914400" cy="914400"/>' +
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
        `<wps:wsp><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp>` +
        '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
    const { parsed } = await convertBody(p(r('Dipnot') + footnoteRef(1)),
        { footnotes: { 1: p(r('Not ') + textBox(p(r('Önce ') + IF_FIELD + r(' sonra')))) } });
    assert.ok(!parsed.footnotes[1].includes('Sayın BaySayın'), parsed.footnotes[1]);
    assert.ok(!parsed.footnotes[1].includes('KSayın'), parsed.footnotes[1]);
    assert.ok(!examples(parsed, 'notesMoved').some(example => example.includes('KSayın')), examples(parsed, 'notesMoved').join(' | '));
});
