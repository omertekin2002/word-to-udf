// A WordprocessingML (w:) element the converter doesn't recognise, where content is written, is
// reported as an unrecognizedContent conversion note where it stands, instead of vanishing: the
// legacy date and page number blocks (w:dayLong, w:pgNum, ...), a master document's subdocument
// (w:subDoc), ink (w:contentPart), and any element nobody has met yet. The elements the converter
// knows at block, paragraph and run level (ECMA-376 Part 1's content models) give no note, and the
// written UDF stays exactly as it was: only the findings change.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { loadConverter, buildDocx, convert, convertBody, findingSummaries } = require('./helpers');
const { petitions } = require('./fixtures/petitions');

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const run = inner => `<w:r>${inner}</w:r>`;
const tbl = cells => '<w:tbl><w:tblGrid>' + cells.map(() => '<w:gridCol w:w="4000"/>').join('') + '</w:tblGrid>' +
    `<w:tr>${cells.map(inner => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`).join('')}</w:tr></w:tbl>`;
const textBox = inner => '<w:r><w:drawing><wp:anchor><wp:extent cx="914400" cy="914400"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    `<wps:wsp><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp>` +
    '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
const del = inner => `<w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z">${inner}</w:del>`;
const footnoteRef = id => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const part = (kind, inner) => ({
    name: `${kind}1.xml`, root: kind === 'header' ? 'hdr' : 'ftr', type: kind,
    id: kind === 'header' ? 'rIdHeader1' : 'rIdFooter1', inner
});
const reference = kind => `<w:${kind}Reference w:type="default" r:id="${kind === 'header' ? 'rIdHeader1' : 'rIdFooter1'}"/>`;
const HEADING_STYLE = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>' +
    '<w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>';

const LEGACY_DATE = ['dayShort', 'dayLong', 'monthShort', 'monthLong', 'yearShort', 'yearLong'];

const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code = 'unrecognizedContent') => plain(parsed.findings).find(f => f.code === code);
const unrecognized = parsed => finding(parsed) || null;

// The elements the converter knows, from ECMA-376 Part 1's content models, as the issue lists them
const RANGE_MARKUP = ['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd',
    'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd',
    'customXmlInsRangeStart', 'customXmlInsRangeEnd', 'customXmlDelRangeStart', 'customXmlDelRangeEnd',
    'customXmlMoveFromRangeStart', 'customXmlMoveFromRangeEnd', 'customXmlMoveToRangeStart', 'customXmlMoveToRangeEnd'];
const REVISIONS = ['proofErr', 'permStart', 'permEnd', 'ins', 'del', 'moveFrom', 'moveTo'];
const KNOWN_BLOCK = ['p', 'tbl', 'sdt', 'customXml', 'altChunk', 'sectPr', ...RANGE_MARKUP, ...REVISIONS];
const KNOWN_PARAGRAPH = ['pPr', 'r', 'hyperlink', 'fldSimple', 'smartTag', 'customXml', 'sdt', 'dir', 'bdo', ...RANGE_MARKUP, ...REVISIONS];
const KNOWN_RUN = ['rPr', 't', 'delText', 'instrText', 'delInstrText', 'tab', 'ptab', 'br', 'cr', 'sym', 'noBreakHyphen',
    'softHyphen', 'fldChar', 'ruby', 'drawing', 'pict', 'object', 'footnoteReference', 'endnoteReference', 'footnoteRef',
    'endnoteRef', 'separator', 'continuationSeparator', 'annotationRef', 'commentReference', 'lastRenderedPageBreak'];

test('the issue\'s reproduction: legacy date blocks are reported where they stand, and nothing else changes', async () => {
    const date = `${run('<w:dayLong/>')}${r(' ')}${run('<w:monthLong/>')}${run('<w:yearLong/>')}`;
    const { parsed, content } = await convertBody(p(r('Tarih: ') + date));
    assert.equal(content, 'Tarih:  ');
    assert.deepEqual(findingSummaries(parsed.findings),
        [{ code: 'unrecognizedContent', count: 3, examples: ['w:dayLong', 'w:monthLong', 'w:yearLong'] }]);
    assert.deepEqual(unrecognized(parsed).occurrences.map(({ location }) => location),
        Array(3).fill({ kind: 'paragraph', paragraph: 1 }));
});

for (const name of [...LEGACY_DATE, 'pgNum']) {
    test(`w:${name} in a body paragraph and in a table cell each gives a located note`, async () => {
        const { parsed } = await convertBody(
            p(r('Başlık'), '<w:pStyle w:val="Heading1"/>') + p(r('Sayfa ') + run(`<w:${name}/>`)) +
            tbl([p(r('Hücre')), p(r(' ') + run(`<w:${name}/>`))]),
            { styles: HEADING_STYLE });
        assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'unrecognizedContent', count: 2, examples: [`w:${name}`] }]);
        assert.deepEqual(unrecognized(parsed).occurrences, [
            { example: `w:${name}`, location: { kind: 'paragraph', paragraph: 2, heading: 'Başlık' } },
            { example: `w:${name}`, location: { kind: 'cell', table: 1, row: 1, cell: 2, heading: 'Başlık' } }
        ]);
    });
}

test('a subdocument (w:subDoc) in a paragraph and ink (w:contentPart) in a run each give one', async () => {
    const { parsed, content } = await convertBody(
        p('<w:subDoc r:id="rIdSub1"/>') + p(r('İmza: ') + run('<w:contentPart r:id="rIdInk1"/>')));
    // The subdocument's paragraph is written empty, as before
    assert.ok(content.endsWith('İmza: '), JSON.stringify(content));
    assert.deepEqual(findingSummaries(parsed.findings),
        [{ code: 'unrecognizedContent', count: 2, examples: ['w:subDoc', 'w:contentPart'] }]);
    assert.deepEqual(unrecognized(parsed).occurrences.map(({ location }) => location),
        [{ kind: 'paragraph', paragraph: 1 }, { kind: 'paragraph', paragraph: 2 }]);
});

test('a made-up w: element at block, paragraph and run level each gives one: the guard is general', async () => {
    const { parsed } = await convertBody(
        p(r('Bir')) + '<w:futureBlock/>' + p(r('İki') + '<w:futureInline/>') + p(r('Üç') + run('<w:futureRun/>')) +
        tbl([p(r('Hücre')) + '<w:futureCellBlock/>']));
    assert.deepEqual(unrecognized(parsed).occurrences, [
        // A block isn't a place of its own: it takes the place of the paragraph before it
        { example: 'w:futureBlock', location: { kind: 'paragraph', paragraph: 1 } },
        { example: 'w:futureInline', location: { kind: 'paragraph', paragraph: 2 } },
        { example: 'w:futureRun', location: { kind: 'paragraph', paragraph: 3 } },
        { example: 'w:futureCellBlock', location: { kind: 'cell', table: 1, row: 1, cell: 1 } }
    ]);
    assert.equal(unrecognized(parsed).count, 4);
});

test('a block-level element before any paragraph is located at the first paragraph', async () => {
    const { parsed } = await convertBody('<w:futureBlock/>' + p(r('Metin')));
    assert.deepEqual(unrecognized(parsed).occurrences, [{ example: 'w:futureBlock', location: { kind: 'paragraph', paragraph: 1 } }]);
});

test('an element inside one that isn\'t recognised isn\'t reported again, and its runs are still written', async () => {
    const { parsed, content } = await convertBody(p(`<w:futureWrapper>${r('içeride')}${run('<w:pgNum/>')}</w:futureWrapper>`));
    assert.equal(content, 'içeride');
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'unrecognizedContent', count: 1, examples: ['w:futureWrapper'] }]);
});

test('inside links, content controls, custom XML, smart tags, simple fields, inserted text and phonetic guides it is found', async () => {
    const wrapped = [
        `<w:hyperlink w:anchor="a">${run('<w:pgNum/>')}</w:hyperlink>`,
        `<w:sdt><w:sdtPr/><w:sdtContent>${run('<w:pgNum/>')}</w:sdtContent></w:sdt>`,
        `<w:customXml w:element="x"><w:customXmlPr/>${run('<w:pgNum/>')}</w:customXml>`,
        `<w:smartTag w:element="x"><w:smartTagPr/>${run('<w:pgNum/>')}</w:smartTag>`,
        `<w:fldSimple w:instr=" AUTHOR "><w:fldData>x</w:fldData>${run('<w:pgNum/>')}</w:fldSimple>`,
        `<w:ins w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z">${run('<w:pgNum/>')}</w:ins>`,
        `<w:dir w:val="rtl">${run('<w:pgNum/>')}</w:dir>`,
        `<w:bdo w:val="rtl">${run('<w:pgNum/>')}</w:bdo>`,
        `<w:r><w:ruby><w:rubyPr/><w:rt>${run('<w:yearLong/>')}</w:rt><w:rubyBase>${run('<w:pgNum/>')}</w:rubyBase></w:ruby></w:r>`
    ];
    for (const inner of wrapped) {
        const { parsed } = await convertBody(p(r('A') + inner));
        assert.deepEqual(unrecognized(parsed) && unrecognized(parsed).examples, ['w:pgNum'], inner);
        assert.equal(unrecognized(parsed).count, 1, inner);
    }
});

test('deleted, moved-away and hidden content, and the branch of mc:AlternateContent not read, give no note', async () => {
    const choice = '<mc:AlternateContent><mc:Choice Requires="w99">' + run('<w:pgNum/>') +
        `</mc:Choice><mc:Fallback>${r('yedek')}</mc:Fallback></mc:AlternateContent>`;
    const { parsed, content } = await convertBody(
        p(r('A') + del(run('<w:pgNum/>'))) +
        p(r('B') + `<w:moveFrom w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z">${run('<w:subDoc/>')}<w:futureInline/></w:moveFrom>`) +
        p(r('C') + run('<w:rPr><w:vanish/></w:rPr><w:pgNum/>')) +
        p(r('D') + choice));
    assert.equal(unrecognized(parsed), null);
    assert.ok(content.includes('yedek'));
});

test('in a run, the branch of mc:AlternateContent that is read is looked in, and the other isn\'t', async () => {
    const alternate = (choice, fallback) => `<mc:AlternateContent><mc:Choice Requires="w99">${choice}</mc:Choice>` +
        `<mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
    const { parsed } = await convertBody(
        p(r('A') + run(alternate('<w:dayLong/>', '<w:pgNum/>'))) +
        p(r('B') + run('<w:rPr><w:vanish/></w:rPr>' + alternate('<w:t>x</w:t>', '<w:yearLong/>'))));
    assert.deepEqual(unrecognized(parsed).occurrences, [{ example: 'w:pgNum', location: { kind: 'paragraph', paragraph: 1 } }]);
    assert.equal(unrecognized(parsed).count, 1);
});

test('a run hidden by its character style gives no note either', async () => {
    const styles = '<w:style w:type="character" w:styleId="Gizli"><w:name w:val="Gizli"/><w:rPr><w:vanish/></w:rPr></w:style>';
    const { parsed } = await convertBody(p(r('A') + run('<w:rPr><w:rStyle w:val="Gizli"/></w:rPr><w:pgNum/>')), { styles });
    assert.equal(unrecognized(parsed), null);
});

test('in a text box it is located at the paragraph anchoring it', async () => {
    const { parsed } = await convertBody(p(r('Metin')) + p(r('Çapa') + textBox(p(r('Kutu ') + run('<w:pgNum/>')) + '<w:futureBlock/>')));
    assert.deepEqual(unrecognized(parsed).occurrences, [
        { example: 'w:pgNum', location: { kind: 'paragraph', paragraph: 2 } },
        { example: 'w:futureBlock', location: { kind: 'paragraph', paragraph: 2 } }
    ]);
});

test('in the header and footer it is located there, even when nothing else is left to write', async () => {
    const { parsed, doc } = await convertBody(p(r('Metin')), {
        parts: [part('header', p(r('Dosya ') + run('<w:pgNum/>')) + '<w:futureBlock/>'), part('footer', p(run('<w:pgNum/>')))],
        sectPr: reference('header') + reference('footer')
    });
    assert.deepEqual(unrecognized(parsed).occurrences, [
        { example: 'w:futureBlock', location: { kind: 'header' } },
        { example: 'w:pgNum', location: { kind: 'header' } },
        { example: 'w:pgNum', location: { kind: 'footer' } }
    ]);
    // The footer had nothing but the page number, so none is written; the header keeps its text
    assert.equal(doc.querySelector('footer'), null);
    assert.ok(doc.querySelector('header'));
});

test('a header or footer field\'s result is left out with the field (headersFooters), not reported again', async () => {
    const field = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>' +
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + run('<w:pgNum/>') + '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
    const { parsed } = await convertBody(p(r('Metin')), {
        parts: [part('footer', p(r('Sayfa ') + field))],
        sectPr: reference('footer')
    });
    assert.equal(unrecognized(parsed), null);
    assert.ok(finding(parsed, 'headersFooters'));
});

test('in a footnote it is located at the reference, marked as in the note', async () => {
    const { parsed } = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(r('Not ') + run('<w:dayLong/>')) + '<w:futureBlock/>' + tbl([p(r('x') + run('<w:pgNum/>')) + '<w:futureCellBlock/>']) }
    });
    const inNote = { kind: 'paragraph', paragraph: 1, note: { kind: 'footnote' } };
    assert.deepEqual(unrecognized(parsed).occurrences.map(({ location }) => location), Array(4).fill(inNote));
    // In document order: the note's own blocks, its first paragraph, then the cell
    assert.deepEqual(unrecognized(parsed).examples, ['w:futureBlock', 'w:dayLong', 'w:futureCellBlock']);
    assert.equal(unrecognized(parsed).count, 4);
});

test('in a footnote, a deleted text box, a guide\'s guide text and what is inside a reported element give no note', async () => {
    const deletedBox = del(textBox(p(r('Silinen ') + run('<w:pgNum/>')) + '<w:futureBlock/>'));
    const inGuide = `<w:r><w:ruby><w:rubyPr/><w:rt>${textBox(p(run('<w:pgNum/>')))}</w:rt><w:rubyBase>${r('漢')}</w:rubyBase></w:ruby></w:r>`;
    const inReported = `<w:futureBlock>${p(r('İç ') + run('<w:pgNum/>'))}${tbl([p(r('x')) + '<w:futureCellBlock/>'])}</w:futureBlock>`;
    const { parsed } = await convertBody(p(r('Metin') + footnoteRef(1)), {
        footnotes: { 1: p(r('Not') + deletedBox + inGuide) + inReported }
    });
    assert.deepEqual(unrecognized(parsed).examples, ['w:futureBlock']);
    assert.equal(unrecognized(parsed).count, 1);
});

test('in the body, a text box inside an element already reported isn\'t reported again', async () => {
    const { parsed } = await convertBody(p(r('A') + `<w:futureWrapper>${textBox(p(r('Kutu ') + run('<w:pgNum/>')) + '<w:futureBlock/>')}</w:futureWrapper>`));
    assert.deepEqual(unrecognized(parsed).occurrences, [{ example: 'w:futureWrapper', location: { kind: 'paragraph', paragraph: 1 } }]);
    assert.equal(unrecognized(parsed).count, 1);
});

test('a parser reused for another file starts afresh', async () => {
    const { DocxParser } = loadConverter();
    const parser = new DocxParser();
    const docx = await buildDocx(p(r('A') + run('<w:pgNum/>')));
    for (let i = 0; i < 2; i++) {
        const parsed = await parser.parse(docx);
        assert.equal(unrecognized(parsed).count, 1);
    }
    assert.equal(unrecognized(await parser.parse(await buildDocx(p(r('Temiz'))))), null);
});

test('no element the converter knows gives a note, at block, paragraph or run level', async () => {
    const blockXml = name => name === 'p' ? p(r('x')) : name === 'tbl' ? tbl([p(r('x'))])
        : name === 'sdt' ? `<w:sdt><w:sdtPr/><w:sdtEndPr/><w:sdtContent>${p(r('x'))}</w:sdtContent></w:sdt>`
            : name === 'customXml' ? `<w:customXml w:element="x"><w:customXmlPr/>${p(r('x'))}</w:customXml>`
                : name === 'sectPr' ? '<w:sectPr/>' : `<w:${name} w:id="1"/>`;
    for (const name of KNOWN_BLOCK) {
        const { parsed } = await convertBody(p(r('Önce')) + blockXml(name) + p(r('Sonra')));
        assert.equal(unrecognized(parsed), null, `block-level w:${name}`);
        const inCell = await convertBody(tbl([p(r('Önce')) + blockXml(name)]));
        assert.equal(unrecognized(inCell.parsed), null, `w:${name} in a cell`);
    }
    for (const name of KNOWN_PARAGRAPH) {
        const xml = name === 'pPr' ? '<w:pPr><w:jc w:val="left"/></w:pPr>' : name === 'r' ? r('x') : `<w:${name} w:id="1">${r('x')}</w:${name}>`;
        const { parsed } = await convertBody(p(xml + r('y')));
        assert.equal(unrecognized(parsed), null, `paragraph-level w:${name}`);
    }
    for (const name of KNOWN_RUN) {
        const { parsed } = await convertBody(p(r('x') + run(`<w:${name}/>`)));
        assert.equal(unrecognized(parsed), null, `run-level w:${name}`);
    }
});

test('elements in other namespaces aren\'t looked at', async () => {
    const { parsed } = await convertBody(
        p(r('x') + '<w14:future xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"/>' +
            run('<w14:other xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"/>')) +
        '<x:block xmlns:x="urn:example"/>');
    assert.equal(unrecognized(parsed), null);
});

test('every petition fixture gives no unrecognizedContent note', async () => {
    for (const petition of petitions) {
        const { parsed } = await convert(await petition.build());
        assert.equal(unrecognized(parsed), null);
    }
});

test('the written UDF is the same as without the elements that aren\'t recognised', async () => {
    const strip = xml => xml.replace(/<w:(?:pgNum|dayLong|subDoc|contentPart|futureBlock|futureInline|futureRun)[^>]*\/>/g, '');
    const body = p(r('Tarih: ') + run('<w:dayLong/>')) + '<w:futureBlock/>' + p('<w:subDoc r:id="rIdSub1"/>') +
        p(r('Sayfa ') + run('<w:pgNum/>') + '<w:futureInline/>' + run('<w:futureRun/>')) +
        tbl([p(r('İmza ') + run('<w:contentPart r:id="rIdInk1"/>'))]);
    const footer = p(r('Sayfa ') + run('<w:pgNum/>'));
    const options = body => ({ parts: [part('footer', body)], sectPr: reference('footer') });
    const reported = await convertBody(body, options(footer));
    const stripped = await convertBody(strip(body), options(strip(footer)));
    assert.equal(reported.xml, stripped.xml);
    assert.equal(unrecognized(stripped.parsed), null);
    // Seven in the body, one in the footer
    assert.equal(unrecognized(reported.parsed).count, 8);
});

test('an element of another namespace between paragraphs, or in a table, is reported when it holds text, by its own name', async () => {
    const foreign = inner => `<x:sarma xmlns:x="urn:ornek">${inner}</x:sarma>`;
    const para = text => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
    const { content, parsed } = await convertBody(para('Bir') + foreign(para('sarılı')) + foreign('<x:ayar/>') +
        `<w:tbl>${foreign(`<w:tr><w:tc>${para('satır')}</w:tc></w:tr>`)}<w:tr><w:tc>${para('A')}</w:tc>` +
        `<w:smartTag w:element="e"><w:tc>${para('hücre')}</w:tc></w:smartTag></w:tr></w:tbl>`);
    assert.ok(content.startsWith('Bir') && content.includes('A'));
    const found = parsed.findings.find(finding => finding.code === 'unrecognizedContent');
    assert.equal(found.count, 3);
    assert.deepEqual([...found.examples], ['x:sarma', 'w:smartTag']);
});
