/**
 * What Word shows but doesn't store as text: EQ and SYMBOL fields with no result, fields that never
 * got one, a field code running over paragraphs, content controls bound to a data store, and
 * superscripts saved as small raised text
 */

const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, findingSummaries, loadConverter, textOf } = require('./helpers');

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const char = (type, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:fldChar w:fldCharType="${type}"/></w:r>`;
const code = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:instrText xml:space="preserve">${text}</w:instrText></w:r>`;
const field = (text, result = '') => char('begin') + code(text) + result + char('end');
const summary = parsed => findingSummaries(parsed.findings).map(({ code: name, examples }) => [name, [...examples]]);
const linesOf = ({ doc, content }) => Array.from(doc.querySelectorAll('elements paragraph'), el => Array.from(el.children, run => textOf(run, content)).join('').trimEnd());

test('an EQ field is its linear text', () => {
    const { equationFieldText } = loadConverter();
    const cases = {
        'EQ \\f(1;2)': '1/2',
        'EQ \\f(Anapara x Oran;36500)': '(Anapara x Oran)/36500',
        'EQ \\f(1,2)': '1/2',
        'EQ \\r(3;x)': '3√(x)',
        'EQ \\r(x)': '√(x)',
        'EQ m\\s\\up8(2)': 'm^2',
        'EQ x\\s\\up8(2)\\s\\do3(n)': 'x^2_n',
        'EQ \\b\\bc\\[(\\f(a;b))': '[a/b]',
        'EQ \\b\\lc\\{(a)': '{a',
        'EQ \\a\\co2(1;2;3;4)': 'matrix([1, 2], [3, 4])',
        'EQ \\i\\su(1;5;x)': '∑_1^5 x',
        'EQ \\o\\ac(○;12)': '⑫',
        'EQ \\o\\ac(○;25)': '(25)',
        'EQ \\l(a;b)': 'a;b',
        'EQ \\x(kutu (iç))': 'kutu (iç)',
        'EQ a\\,b\\\\c': 'a,b\\c',
        'EQ \\f(1;2) \\* MERGEFORMAT': '1/2',
        'EQ \\f(1;2': '1/2',
        EQ: '',
        'DATE x': ''
    };
    for (const [instruction, text] of Object.entries(cases)) assert.equal(equationFieldText(instruction), text, instruction);
});

test('EQ and SYMBOL fields with no result, or an empty one, are written as Word draws them', async () => {
    const result = await convertBody(
        p(r('Oran ') + field(' EQ \\f(1;2) ') + r(' son')) +
        p(field(' EQ \\f(3;4) ', char('separate'))) +
        p(field(' SYMBOL 254 \\f "Wingdings" \\s 14 ')) +
        p(field(' SYMBOL 208 ') + field(' SYMBOL 0x20BA \\u ')) +
        p('<w:fldSimple w:instr=" SYMBOL 65 \\f Arial "/>') +
        p(field(' EQ \\f(5;6) ', char('separate') + r('stored'))));
    assert.deepEqual(linesOf(result), ['Oran 1/2 son', '3/4', '☑', 'Ğ₺', 'A', 'stored']);
    assert.equal(result.doc.querySelector('content[size="14"]').getAttribute('length'), '1');
    assert.equal(result.doc.querySelector('content[family="Arial"]').getAttribute('length'), '1');
    const notes = summary(result.parsed);
    assert.deepEqual(notes.map(([name]) => name).sort(), ['equations', 'symbols']);
    assert.deepEqual(notes.find(([name]) => name === 'equations')[1], ['1/2', '3/4']);
});

test('a field that stores no result is reported by its code; silent and empty-result fields are not', async () => {
    const note = { footnotes: { 1: p(r('Dipnot ') + field(' DOCVARIABLE Dosya ')) } };
    const { parsed } = await convertBody(
        p(r('Karekod ') + field(' DISPLAYBARCODE "x" QR ')) + p('<w:fldSimple w:instr=" DOCPROPERTY Konu "/>') +
        p(field(' XE "dizin" ') + field(' IF 1 = 2 "a" "" ') + field(' AUTHOR ', char('separate')) + field(' TITLE ', char('separate') + r('Başlık'))) +
        p(char('begin', '<w:vanish/>') + code(' COMMENTS ', '<w:vanish/>') + char('end', '<w:vanish/>')) +
        p(r('Metin') + '<w:r><w:footnoteReference w:id="1"/></w:r>'), note);
    const empty = summary(parsed).find(([name]) => name === 'emptyFields');
    // Notes are read before the body
    assert.deepEqual(empty[1].sort(), ['DISPLAYBARCODE', 'DOCPROPERTY', 'DOCVARIABLE']);
});

test('the paragraph marks inside a field code join its lines, with no blank paragraph and no note', async () => {
    const body = p(r('Üst')) + p(r('Önce ') + char('begin') + code(' IF 1 = 1 "')) + p(code('Sonuç"')) +
        p(code(' ""') + char('separate') + r('Sonuç bir')) + p(r('Sonuç iki') + char('end')) + p(r('Alt'));
    const result = await convertBody(body);
    assert.deepEqual(linesOf(result), ['Üst', 'Önce Sonuç bir', 'Sonuç iki', 'Alt']);
    assert.deepEqual(summary(result.parsed), []);
    // A header's fields are left out; what stands around one is still one paragraph
    const parts = [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p(r('ANTET ') + char('begin') + code(' IF 1')) + p(code(' = 1 ') + char('separate') + r('x') + char('end') + r('son')) }];
    const header = await convertBody(p(r('Metin')), { parts, sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>' });
    assert.equal(header.doc.querySelectorAll('header paragraph').length, 1);
    // A field that never ends hides nothing
    assert.equal(linesOf(await convertBody(p(r('a') + char('begin') + code(' IF ')) + p(r('b')))).length, 2);
});

const ITEM_RELS = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>';
const STORE = '{11111111-2222-3333-4444-555555555555}';

/** convertBody options of a package whose data store holds the given elements */
function store(inner, options = {}) {
    return {
        ...options,
        relationships: { rIdStore: ['customXml', '../customXml/item1.xml'] },
        files: {
            'customXml/_rels/item1.xml.rels': Buffer.from(ITEM_RELS),
            'customXml/item1.xml': Buffer.from(`<d:dosya xmlns:d="urn:ornek">${inner}</d:dosya>`),
            'customXml/itemProps1.xml': Buffer.from(`<ds:datastoreItem ds:itemID="${STORE}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>`)
        }
    };
}
const control = (path, kind, content, extra = '') => `<w:sdt><w:sdtPr>${extra}<w:dataBinding w:prefixMappings="xmlns:ns0='urn:ornek'" w:xpath="${path}" w:storeItemID="${STORE}"/>${kind}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const TEXT = '<w:text/>';

test('a bound content control is written with the value its data store holds, in its own formatting', async () => {
    const result = await convertBody(
        p(r('Davacı: ') + control('/ns0:dosya[1]/ns0:ad[2]', TEXT, r('ESKİ', '<w:b/>') + r(' AD', '<w:b/>'))) +
        p(control('/ns0:dosya/ns0:ad[1]/@tc', TEXT, r('000'))) +
        p(control('/ns0:dosya/ns0:tarih', '<w:date w:fullDate="2020-01-01T00:00:00Z"><w:dateFormat w:val="d MMMM yyyy"/><w:lid w:val="tr-TR"/></w:date>', r('1 Ocak 2020'))) +
        p(control('/ns0:dosya/ns0:il', '<w:dropDownList><w:listItem w:displayText="Ankara" w:value="06"/></w:dropDownList>', r('İstanbul'))) +
        control('/ns0:dosya/ns0:mahkeme', TEXT, p(r('Seçin', '<w:color w:val="808080"/>')), '<w:showingPlcHdr/>') +
        p(control('/ns0:dosya/ns0:ayni', TEXT, r('AYNI'))),
        store('<d:ad tc="111">Bir</d:ad><d:ad>YENİ AD</d:ad><d:tarih>2026-03-05</d:tarih><d:il>06</d:il><d:mahkeme>1. Asliye</d:mahkeme><d:ayni>AYNI</d:ayni>'));
    assert.deepEqual(linesOf(result), ['Davacı: YENİ AD', '111', '5 Mart 2026', 'Ankara', '1. Asliye', 'AYNI']);
    assert.ok(result.doc.querySelector('content[bold]'));
    assert.equal(result.doc.querySelector('content[foreground]'), null);
    const [[name, examples]] = summary(result.parsed);
    assert.equal(name, 'boundControls');
    assert.equal(examples[0], 'ESKİ AD → YENİ AD');
    assert.equal(result.parsed.findings.find(finding => finding.code === 'boundControls').count, 5);
});

test('a bound control whose value cannot be read or shown keeps its text', async () => {
    const result = await convertBody(
        p(control('/ns0:dosya/ns0:yok', TEXT, r('Bir'))) + p(control('//ns0:ad', TEXT, r('İki'))) +
        p(control('/ns0:dosya/ns0:ad', '<w:richText/>', r('Üç'))) + p(control('/ns0:dosya/ns0:bos', TEXT, r('Dört'))) +
        p(control('/ns0:dosya/ns0:ad', '<w:dropDownList/>', r('Beş'))) +
        p(control('/ns0:dosya', TEXT, r('Altı'))),
        store('<d:ad>YENİ</d:ad><d:bos/>'));
    assert.deepEqual(linesOf(result), ['Bir', 'İki', 'Üç', 'Dört', 'Beş', 'Altı']);
    assert.deepEqual(summary(result.parsed), [['boundControls', ['Dört → ""', 'Beş → YENİ']]]);
});

test('bound controls are refreshed in headers and notes too', async () => {
    const bound = p(control('/ns0:dosya/ns0:ad', TEXT, r('ESKİ')));
    const { content, parsed } = await convertBody(p(r('Metin') + '<w:r><w:footnoteReference w:id="1"/></w:r>'), store('<d:ad>YENİ</d:ad>', {
        footnotes: { 1: bound },
        parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: bound }],
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>'
    }));
    assert.equal(content.split('YENİ').length, 3);
    assert.ok(!content.includes('ESKİ'));
    assert.equal(parsed.findings.find(finding => finding.code === 'boundControls').count, 2);
});

test('small raised text is a superscript of the text beside it; raised text of the same size is not', async () => {
    const raised = (text, size) => r(text, `<w:position w:val="8"/><w:sz w:val="${size}"/>`);
    const { doc, content, parsed } = await convertBody(p(r('100 m', '<w:sz w:val="24"/>') + raised('2', 14) + r(' alan', '<w:sz w:val="24"/>')));
    const mark = doc.querySelector('content[superscript]');
    assert.deepEqual([textOf(mark, content), mark.getAttribute('size')], ['2', '12']);
    assert.deepEqual(summary(parsed), []);
    const same = await convertBody(p(r('metin', '<w:sz w:val="24"/>') + raised('yüksek', 24)) + p(raised('tek', 14)));
    assert.equal(same.doc.querySelector('content[superscript]'), null);
    assert.deepEqual(summary(same.parsed).map(([name]) => name), ['characterSpacing']);
});

test('a tab typed in an equation is a tab', async () => {
    const math = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>a\tb</m:t></m:r></m:oMath>';
    assert.equal((await convertBody(p(math))).doc.querySelectorAll('tab').length, 1);
});

test('brackets in an EQ field keep the separators in them, however deep they are', async () => {
    const eq = code => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> EQ ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const result = await convertBody(p(eq('\\f(Toplam (100,50),2)')) + p(eq('\\f((a;b);2,5)')));
    assert.deepEqual(linesOf(result), ['(Toplam (100,50))/2', '((a;b))/2,5']);
    const deep = '('.repeat(30000);
    assert.ok((await convertBody(p(eq(`\\f(${deep}1;2)`)))).content.includes(deep));
});

test('a symbol code XML cannot hold or the code page leaves empty is not written', async () => {
    const field = code => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> SYMBOL ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const result = await convertBody(p(r('a') + field('65535 \\u') + field('129') + r('b')));
    assert.deepEqual(linesOf(result), ['ab']);
    assert.deepEqual(summary(result.parsed), [['emptyFields', ['SYMBOL']]]);
    const symEx = '<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="w16se"><w16se:symEx xmlns:w16se="http://schemas.microsoft.com/office/word/2015/wordml/symex" w16se:char="FFFF"/></mc:Choice></mc:AlternateContent></w:r>';
    assert.deepEqual(linesOf(await convertBody(p(symEx + r('x')))), ['x']);
});

test('document properties that cannot be read, or a language tag that cannot, do not stop the conversion', async () => {
    const options = store('<d:tarih>2026-03-05</d:tarih>');
    options.files['docProps/core.xml'] = Buffer.from('<cp:core');
    const date = '<w:date><w:dateFormat w:val="d MMMM yyyy"/><w:lid w:val="tr_TR_x"/></w:date>';
    const result = await convertBody(p(control('/ns0:dosya/ns0:tarih', date, r('1 Ocak 2020'))), options);
    assert.deepEqual(linesOf(result), ['5 Mart 2026']);
});
