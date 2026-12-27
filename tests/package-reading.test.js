const { test } = require('node:test');
const assert = require('node:assert/strict');
const JSZip = require('jszip');
const { JSDOM } = require('jsdom');
const { buildDocx, convert, convertBody, loadConverter, findingSummaries, textOf } = require('./helpers');

// Files other programs write give the same document in other valid forms: another namespace prefix,
// Strict Open XML, part names in other letter case, another encoding. They convert as Word's own do.
// A damaged part is read as far as it can be, and reported.

const { DOMParser } = new JSDOM('').window;
const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64');

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const picture = '<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><a:graphic><a:graphicData>' +
    '<pic:pic><pic:blipFill><a:blip r:embed="rId_logo"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const footnote = id => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
const headerPart = inner => ({ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner });

/** A document using every supporting part, whose meaning is mostly in attributes */
const BODY = p(r('BAŞLIK', '<w:b/><w:color w:val="FF0000"/><w:sz w:val="32"/>'), '<w:jc w:val="center"/>') +
    p(r('Görünen metin', '<w:vanish w:val="0"/><w:b w:val="0"/>') + footnote(1) + r('.'), '<w:pStyle w:val="Govde"/><w:ind w:left="720"/>') +
    p(r('Madde'), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') +
    '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="6000"/></w:tblGrid>' +
    `<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/><w:shd w:val="clear" w:fill="DDDDDD"/></w:tcPr>${p(r('Hücre'))}</w:tc></w:tr></w:tbl>` +
    p(r('Önce') + '<w:r><w:br w:type="page"/></w:r>' + r('Sonra')) +
    p('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> MACROBUTTON NoMacro [Davacı adı] </w:instrText></w:r>' +
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>') +
    p(picture);
const OPTIONS = {
    styles: '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>' +
        '<w:style w:type="paragraph" w:styleId="Govde"><w:pPr><w:jc w:val="both"/></w:pPr><w:rPr><w:i/></w:rPr></w:style>',
    numbering: '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1)"/></w:lvl></w:abstractNum>' +
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>',
    settings: '<w:defaultTabStop w:val="708"/>',
    footnotes: { 1: p(r('Dipnot metni')) },
    media: { 'logo.png': PNG },
    sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417"/>',
    parts: [headerPart(p(r('Üst bilgi')))]
};

/** The document of BODY and OPTIONS, with every part passed through a change: (name, text) => text, or [new name, text or bytes] */
async function repackaged(change, body = BODY, options = OPTIONS) {
    const source = await JSZip.loadAsync(await buildDocx(body, options));
    const zip = new JSZip();
    for (const file of Object.values(source.files)) {
        if (file.dir) continue;
        const isXml = /\.(?:xml|rels)$/.test(file.name);
        const changed = change(file.name, isXml ? await file.async('string') : await file.async('nodebuffer'));
        const [name, data] = Array.isArray(changed) ? changed : [file.name, changed];
        if (data !== null) zip.file(name, data);
    }
    return zip.generateAsync({ type: 'nodebuffer' });
}
const xmlOnly = change => (name, data) => typeof data === 'string' && /^word\/[^/]*\.xml$/.test(name) ? change(data) : data;
/** The change made to one part only */
const inPart = (part, change) => (name, data) => name === part ? change(data) : data;

const reference = convertBody(BODY, OPTIONS);
/** The document converts to the very UDF, with the very notes, that Word's form of it does */
async function assertSameAsWords(docx, message) {
    const expected = await reference;
    const result = await convert(docx);
    assert.equal(result.xml, expected.xml, message);
    assert.deepEqual(findingSummaries(result.parsed.findings), findingSummaries(expected.parsed.findings), message);
}
const damaged = parsed => findingSummaries(parsed.findings).filter(finding => finding.code === 'damagedParts');
const bodyTexts = (doc, content) => [...doc.querySelectorAll('elements > paragraph')]
    .map(el => [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join(''));

test('the reference document shows what each of its parts gives', async () => {
    const { content, xml, parsed } = await reference;
    for (const shown of ['BAŞLIK', 'Görünen metin', 'Dipnot metni', '[Davacı adı]', 'Üst bilgi']) assert.ok(content.includes(shown), shown);
    assert.match(xml, /<image /);
    assert.match(xml, /NUMBER_TYPE_CHAR_SMALL_PARENTHESIS/);
    assert.deepEqual(damaged(parsed), []);
});

test('a WordprocessingML prefix other than w converts the same, in every part or in one', async () => {
    const prefixed = xml => xml.replace(/(<\/?|\s)w:/g, '$1ns0:').replace('xmlns:w=', 'xmlns:ns0=');
    await assertSameAsWords(await repackaged(xmlOnly(prefixed)), 'every part');
    for (const part of ['document', 'styles', 'numbering', 'footnotes', 'header1']) {
        await assertSameAsWords(await repackaged(inPart(`word/${part}.xml`, prefixed)), part);
    }
});

test('Word\'s namespace as the default one, with another prefix for attributes, converts the same', async () => {
    await assertSameAsWords(await repackaged(xmlOnly(xml => xml.replace(/(<\/?)w:/g, '$1').replace(/\sw:/g, ' q:')
        .replace('xmlns:w=', `xmlns="${WORD_NS}" xmlns:q=`))));
});

test('a prefix bound on an inner element, and w: bound to another namespace there, are read by their namespace', async () => {
    const { doc, content, parsed } = await convertBody(
        `<x:p xmlns:x="${WORD_NS}"><x:pPr><x:jc x:val="center"/></x:pPr><x:r><x:t>Ortada</x:t></x:r></x:p>` +
        `<x:p xmlns:x="${WORD_NS}" xmlns:w="urn:baska"><x:pPr><x:jc w:val="center" x:val="right"/></x:pPr><x:r><x:t>Sağda</x:t></x:r></x:p>`);
    assert.deepEqual(bodyTexts(doc, content), ['Ortada', 'Sağda']);
    assert.deepEqual([...parsed.elements].map(paragraph => paragraph.alignment), ['center', 'right']);
});

test('prefixed .rels parts are read', async () => {
    await assertSameAsWords(await repackaged((name, data) => !name.endsWith('.rels') ? data
        : data.replace(/(<\/?)Relationship/g, '$1ns0:Relationship').replace('xmlns=', 'xmlns:ns0=')));
});

const strictUris = text => text.replace(/http:\/\/schemas\.openxmlformats\.org\/(wordprocessingml|drawingml|officeDocument)\/2006\//g,
    'http://purl.oclc.org/ooxml/$1/');

test('drawn fields, theme colors and bound controls are read in a part with another prefix and in Strict form', async () => {
    const id = '{11111111-2222-3333-4444-555555555555}';
    const body = p('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> SYMBOL 254 \\f "Wingdings" \\s 14 </w:instrText></w:r>' +
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>') +
        p(r('vurgu', '<w:color w:val="auto" w:themeColor="accent2"/>')) +
        p(`<w:sdt><w:sdtPr><w:dataBinding w:prefixMappings="xmlns:ns0='urn:ornek'" w:xpath="/ns0:dosya[1]/ns0:ad[1]" w:storeItemID="${id}"/><w:text/></w:sdtPr>` +
            `<w:sdtContent>${r('ESKİ')}</w:sdtContent></w:sdt>` + r('son'));
    const options = {
        theme: '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T"><a:themeElements><a:clrScheme name="R">' +
            '<a:accent2><a:srgbClr val="C00000"/></a:accent2></a:clrScheme></a:themeElements></a:theme>',
        relationships: { rIdStore: ['customXml', '../customXml/item1.xml'] },
        files: {
            'customXml/_rels/item1.xml.rels': Buffer.from('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" ' +
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>'),
            'customXml/item1.xml': Buffer.from('<d:dosya xmlns:d="urn:ornek"><d:ad>YENİ </d:ad></d:dosya>'),
            'customXml/itemProps1.xml': Buffer.from(`<ds:datastoreItem ds:itemID="${id}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>`)
        }
    };
    const expected = await convertBody(body, options);
    assert.deepEqual(bodyTexts(expected.doc, expected.content).map(text => text.trim()), ['☑', 'vurgu', 'YENİ son']);
    assert.match(expected.xml, new RegExp(`foreground="${0xFFC00000 | 0}"`));
    const prefixed = xmlOnly(xml => xml.replace(/(<\/?|\s)w:/g, '$1ns0:').replace('xmlns:w=', 'xmlns:ns0='));
    const strict = (name, data) => typeof data === 'string' ? strictUris(data) : data;
    for (const change of [prefixed, strict]) assert.equal((await convert(await repackaged(change, body, options))).xml, expected.xml);
});

test('a Strict Open XML document converts the same', async () => {
    await assertSameAsWords(await repackaged((name, data) => typeof data === 'string' && name !== '[Content_Types].xml' ? strictUris(data) : data));
});

test('a Strict namespace written in a document\'s text stays as it is written', async () => {
    const text = 'xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main"';
    const { doc, content } = await convert(await repackaged((name, data) => typeof data === 'string' && name.startsWith('word/')
        ? strictUris(data) : data, p(r(text)) + p('<w:r><w:t><![CDATA[<a xmlns="http://purl.oclc.org/ooxml/drawingml/main">]]></w:t></w:r>'), {}));
    assert.deepEqual(bodyTexts(doc, content), [text, '<a xmlns="http://purl.oclc.org/ooxml/drawingml/main">']);
});

test('part names that differ in case, percent-encoding or slashes are found', async () => {
    const renames = {
        'capitals': name => name.replace('word/footnotes', 'word/FootNotes').replace('word/styles', 'word/Styles')
            .replace('word/header1', 'word/HEADER1').replace('logo.png', 'Logo.PNG').replace('numbering', 'Numbering'),
        'folder and main part': name => name.replace(/^word\/_rels\/document/, 'Word/_rels/Document').replace(/^word\/document/, 'Word/Document').replace(/^word\//, 'Word/'),
        'backslashes': name => name.replace(/^word\/(.*)/, (all, rest) => `word\\${rest.replace(/\//g, '\\')}`)
    };
    for (const [what, rename] of Object.entries(renames)) {
        await assertSameAsWords(await repackaged((name, data) => [rename(name), data]), what);
    }
    await assertSameAsWords(await repackaged((name, data) => name.endsWith('document.xml.rels') ? data.replace('logo.png', 'imza%201.png')
        : [name.replace('logo.png', 'imza 1.png'), data]), 'percent-encoded target');
});

test('the exact part name wins, and an ambiguous one finds nothing', async () => {
    const { DocxParser } = loadConverter();
    const parser = new DocxParser();
    parser.zip = new JSZip();
    for (const name of ['word/a.xml', 'word/A.xml', 'word/I.xml']) parser.zip.file(name, name);
    assert.equal(parser.partFile('word/a.xml').name, 'word/a.xml');
    assert.equal(parser.partFile('word/A.xml').name, 'word/A.xml');
    assert.equal(parser.partFile('WORD/a.xml'), null);
    assert.equal(parser.partFile('word/i.xml').name, 'word/I.xml');
    assert.equal(parser.partFile('word/100%.xml'), null);
});

/** Turkish text as windows-1254 bytes */
const windows1254 = text => Buffer.from([...text].map(letter =>
    ({ Ğ: 0xD0, İ: 0xDD, Ş: 0xDE, ğ: 0xF0, ı: 0xFD, ş: 0xFE })[letter] || letter.charCodeAt(0)));

test('a part in the encoding its XML declaration names keeps its Turkish letters', async () => {
    const legacy = xml => windows1254(xml.replace('encoding="UTF-8"', 'encoding="windows-1254"'));
    await assertSameAsWords(await repackaged(xmlOnly(legacy)));
    // Valid UTF-8 is UTF-8, whatever it declares
    await assertSameAsWords(await repackaged(xmlOnly(xml => xml.replace('encoding="UTF-8"', 'encoding="windows-1254"'))));
});

test('bytes that stand for no character are reported', async () => {
    const { content, parsed } = await convert(await repackaged(inPart('word/document.xml',
        xml => Buffer.concat([Buffer.from(xml.split('#')[0]), Buffer.from([0xDE]), Buffer.from(xml.split('#')[1])])), p(r('Hatalı #bayt')), {}));
    assert.equal(content, 'Hatalı \uFFFDbayt');
    assert.deepEqual(damaged(parsed), [{ code: 'damagedParts', count: 1, examples: ['document.xml'] }]);
    // One the document holds itself is no damage
    assert.deepEqual(damaged((await convertBody(p(r('Hatalı \uFFFD')))).parsed), []);
});

test('an unescaped & or a character XML doesn\'t allow in a note or header loses no text, and is reported', async () => {
    const notes = { footnotes: { 1: p(r('Birinci')), 2: p(r('A #& B &nbsp;&#1; &amp; <![CDATA[C & D]]>')), 3: p(r('Üçüncü')) } };
    const { content, parsed } = await convert(await repackaged(inPart('word/footnotes.xml', xml => xml.replace('#', '\x02')),
        p(r('Metin') + footnote(1) + footnote(2) + footnote(3)), notes));
    for (const shown of ['Birinci', 'A & B &nbsp; & C & D', 'Üçüncü']) assert.ok(content.includes(shown), `${shown}: ${content}`);
    assert.deepEqual(damaged(parsed), [{ code: 'damagedParts', count: 1, examples: ['footnotes.xml'] }]);

    const header = await convert(await repackaged(inPart('word/header1.xml', xml => xml.replace('bilgi', 'A & B')), p(r('Gövde')),
        { sectPr: OPTIONS.sectPr, parts: OPTIONS.parts }));
    assert.ok(header.content.includes('Üst A & B'), header.content);
    assert.deepEqual(damaged(header.parsed), [{ code: 'damagedParts', count: 1, examples: ['header1.xml'] }]);
});

test('a notes part that breaks off is read up to there, and the lost note is reported where it is referred to', async () => {
    const notes = { footnotes: { 1: p(r('Birinci not')), 2: p(r('İkinci uzun not')), 3: p(r('Üçüncü not')) } };
    const breaks = { 'cut off': xml => xml.slice(0, xml.indexOf(' uzun')), 'a tag that does not match': xml => xml.replace(' uzun not</w:t>', '</w:x>') };
    for (const [what, cut] of Object.entries(breaks)) {
        const { doc, content, parsed } = await convert(await repackaged(inPart('word/footnotes.xml', cut),
            p(r('Bir') + footnote(1) + r(' iki') + footnote(2) + r(' üç') + footnote(3)), notes));
        assert.equal(bodyTexts(doc, content)[0], 'Bir1 iki2 üç', what);
        assert.ok(content.includes('Birinci not') && content.includes('2. İkinci') && !content.includes('Empty'), content);
        assert.deepEqual(damaged(parsed), [{ code: 'damagedParts', count: 2, examples: ['footnotes.xml'] }], what);
        assert.deepEqual(JSON.parse(JSON.stringify(parsed.findings))[0].occurrences.map(({ location }) => location.kind), ['document', 'paragraph'], what);
    }
});

test('a damaged styles part keeps the styles that are whole', async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="Bir"><w:rPr><w:b/></w:rPr></w:style>' +
        '<w:style w:type="paragraph" w:styleId="Iki"><w:rPr><w:i/><w:b/></w:rPr></w:style>';
    const { parsed } = await convert(await repackaged(inPart('word/styles.xml', xml => xml.slice(0, xml.lastIndexOf('<w:b/>'))),
        p(r('Bir'), '<w:pStyle w:val="Bir"/>') + p(r('İki'), '<w:pStyle w:val="Iki"/>'), { styles }));
    assert.deepEqual([...parsed.elements].map(({ runs }) => [runs[0].bold, runs[0].italic]), [[true, false], [false, false]]);
    assert.deepEqual(damaged(parsed), [{ code: 'damagedParts', count: 1, examples: ['styles.xml'] }]);
});

test('missing parts the document refers to are reported; parts nothing refers to are not', async () => {
    const without = names => (name, data) => names.includes(name) ? [name, null] : data;
    const { parsed, content } = await convert(await repackaged(without(['word/footnotes.xml', 'word/header1.xml', 'word/styles.xml'])));
    assert.ok(content.includes('Görünen metin'));
    assert.deepEqual(damaged(parsed), [{ code: 'damagedParts', count: 3, examples: ['styles.xml', 'header1.xml', 'footnotes.xml'] }]);

    const unused = await convert(await repackaged(without(['word/footnotes.xml', 'word/header1.xml']), p(r('Gövde')),
        { footnotes: OPTIONS.footnotes, parts: OPTIONS.parts }));
    assert.deepEqual(damaged(unused.parsed), []);
    // A hidden or deleted reference shows no note
    const hidden = await convertBody(p(r('Gövde') + '<w:r><w:rPr><w:vanish/></w:rPr><w:footnoteReference w:id="7"/></w:r>' +
        '<w:del><w:r><w:footnoteReference w:id="8"/></w:r></w:del>'));
    assert.deepEqual(damaged(hidden.parsed), []);
});

test('a missing first-page or even-page header is reported, also beside one whose content is lost', async () => {
    const parts = [headerPart(p(r('İlk sayfa'))), { name: 'header2.xml', root: 'hdr', type: 'header', id: 'rIdHeader2', inner: p(r('Çift sayfa')) }];
    const sectPr = '<w:headerReference w:type="first" r:id="rIdHeader1"/><w:headerReference w:type="even" r:id="rIdHeader2"/><w:titlePg/>';
    const { parsed } = await convert(await repackaged((name, data) => name === 'word/header2.xml' ? [name, null] : data,
        p(r('Gövde')), { parts, sectPr }));
    assert.deepEqual(findingSummaries(parsed.findings), [
        { code: 'damagedParts', count: 1, examples: ['header2.xml'] }, { code: 'headersFooters', count: 1, examples: [] }]);
});

test('a comment or CDATA section that is never closed ends what is read of a part', async () => {
    const notes = { footnotes: { 1: p(r('Birinci not')) } };
    for (const open of ['<!-- ', '<![CDATA[ ', '<? ']) {
        // Many of them must not mean as many searches to the end of the part
        const { content, parsed } = await convert(await repackaged(inPart('word/footnotes.xml',
            xml => xml.replace('</w:footnotes>', open.repeat(100000))), p(r('Metin') + footnote(1)), notes));
        assert.ok(content.endsWith('1. Birinci not'), open);
        assert.deepEqual(damaged(parsed), [{ code: 'damagedParts', count: 1, examples: ['footnotes.xml'] }], open);
    }
});

test('a damaged main document part is still refused', async () => {
    const { DocxParser } = loadConverter();
    const docx = await repackaged(inPart('word/document.xml', xml => xml.replace('BAŞLIK', 'A & B')));
    await assert.rejects(new DocxParser().parse(docx), error => error.code === 'corrupt');
});

test('one picture whose data is damaged is left out, and the rest converts', async () => {
    const media = { 'logo.png': PNG, 'bozuk.png': Buffer.alloc(5000, 'imza') };
    const docx = await (await JSZip.loadAsync(await buildDocx(p(r('Önce')) + p(picture.replace('rId_logo', 'rId_bozuk')) + p(picture), { media })))
        .generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
    // The first bytes of the entry's compressed data, after its local header
    const local = docx.indexOf(Buffer.from('word/media/bozuk.png'));
    docx.fill(0xFF, local + 20, local + 26);
    const { content, xml, parsed } = await convert(docx);
    assert.ok(content.startsWith('Önce'));
    assert.equal(xml.match(/<image /g).length, 1);
    assert.deepEqual(findingSummaries(parsed.findings).map(({ code, count }) => [code, count]), [['missingImage', 1]]);
});

test('a content control or a cell with more blocks than a call takes arguments is read', () => {
    const { DocxParser } = loadConverter();
    const parser = new DocxParser();
    const count = 130000;
    const doc = new DOMParser().parseFromString(
        `<w:body xmlns:w="${WORD_NS}"><w:sdt><w:sdtContent>${'<w:p/>'.repeat(count)}</w:sdtContent></w:sdt></w:body>`, 'text/xml');
    assert.equal(parser.contentChildren(doc.documentElement).length, count);

    const paragraphs = Array.from({ length: count }, () => ({ type: 'paragraph' }));
    assert.equal(parser.flattenToParagraphs([{ type: 'table', rows: [{ cells: [{ paragraphs }] }] }]).length, count);
});
