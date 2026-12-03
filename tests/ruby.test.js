const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

// Phonetic guides (Home > Phonetic Guide): a run holding w:ruby, whose base text (w:rubyBase) Word
// shows with a small guide (w:rt) above it. The base text's runs are written where the guide stands,
// each with its own formatting; the guide text isn't written, and each guide is reported as a
// phoneticGuides conversion note.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
/** A phonetic guide: the guide's runs and the base text's runs, as Word writes them */
const ruby = (base, guide, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:ruby><w:rubyPr><w:rubyAlign w:val="distributeSpace"/>` +
    '<w:hps w:val="10"/><w:hpsRaise w:val="22"/><w:hpsBaseText w:val="24"/><w:lid w:val="ja-JP"/></w:rubyPr>' +
    `<w:rt>${guide}</w:rt><w:rubyBase>${base}</w:rubyBase></w:ruby></w:r>`;
const del = inner => `<w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z">${inner}</w:del>`;
const delRun = text => `<w:r><w:delText xml:space="preserve">${text}</w:delText></w:r>`;
const tbl = cells => '<w:tbl><w:tblGrid>' + cells.map(() => '<w:gridCol w:w="4000"/>').join('') + '</w:tblGrid>' +
    `<w:tr>${cells.map(inner => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`).join('')}</w:tr></w:tbl>`;
const textBox = inner => '<w:r><w:drawing><wp:anchor><wp:extent cx="914400" cy="914400"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    `<wps:wsp><wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx></wps:wsp>` +
    '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
const footnoteRef = id => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const HEADING_STYLE = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>' +
    '<w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>';

const plain = value => JSON.parse(JSON.stringify(value));
const finding = (parsed, code) => plain(parsed.findings).find(f => f.code === code);

/** Text of each body paragraph, from the CDATA pool */
const bodyParagraphs = (doc, content) => [...doc.querySelectorAll('elements > paragraph')]
    .map(el => [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join(''));

/** The content element holding exactly this text */
const elementWithText = (doc, content, text) => {
    const found = [...doc.querySelectorAll('elements content[startOffset]')].filter(el => textOf(el, content) === text);
    assert.equal(found.length, 1, `${JSON.stringify(text)} is held by ${found.length} elements`);
    return found[0];
};

test('the issue\'s reproduction: the base text is written where it stands, the guide is reported', async () => {
    const { doc, content, parsed } = await convertBody(p(r('Önce ') + ruby(r('漢'), r('かん')) + r(' sonra')));
    assert.deepEqual(bodyParagraphs(doc, content), ['Önce 漢 sonra']);
    assert.ok(!content.includes('かん'));
    assert.deepEqual(findingSummaries(parsed.findings), [{ code: 'phoneticGuides', count: 1, examples: ['漢 → かん'] }]);
    assert.deepEqual(finding(parsed, 'phoneticGuides').occurrences,
        [{ example: '漢 → かん', location: { kind: 'paragraph', paragraph: 1 } }]);
});

test('each base run keeps its own formatting, resolved as for any run', async () => {
    const styles = '<w:style w:type="character" w:styleId="Vurgu"><w:name w:val="Vurgu"/><w:rPr><w:i/></w:rPr></w:style>';
    const { doc, content, parsed } = await convertBody(
        p(r('Ad: ') + ruby(r('山', '<w:b/><w:sz w:val="32"/>') + r('田', '<w:rStyle w:val="Vurgu"/>'), r('やま') + r('だ')) + r(' bey')),
        { styles });
    assert.deepEqual(bodyParagraphs(doc, content), ['Ad: 山田 bey']);
    const yama = elementWithText(doc, content, '山');
    assert.equal(yama.getAttribute('bold'), 'true');
    assert.equal(yama.getAttribute('size'), '16');
    const da = elementWithText(doc, content, '田');
    assert.equal(da.getAttribute('italic'), 'true');
    assert.equal(da.getAttribute('bold'), null);
    assert.deepEqual(finding(parsed, 'phoneticGuides').examples, ['山田 → やまだ']);
});

test('a guide whose base text is hidden or deleted writes and reports nothing', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('A ') + ruby(r('漢', '<w:vanish/>'), r('かん'))) +
        p(r('B ') + ruby(del(delRun('字')), r('じ'))) +
        p(r('C ') + ruby('', r('なし'))));
    assert.deepEqual(bodyParagraphs(doc, content), ['A ', 'B ', 'C ']);
    assert.ok(!content.includes('かん') && !content.includes('じ') && !content.includes('なし'));
    assert.equal(finding(parsed, 'phoneticGuides'), undefined);
    // The hidden base text is hidden text, as any other
    assert.deepEqual(finding(parsed, 'hiddenText').examples, ['漢']);
});

test('a guide with no guide text gives the base text alone, and part-hidden base text its shown part', async () => {
    const { doc, content, parsed } = await convertBody(
        p(ruby(r('漢'), '')) + p(ruby(r('山') + r('田', '<w:vanish/>'), r('やまだ'))));
    assert.deepEqual(bodyParagraphs(doc, content), ['漢', '山']);
    assert.deepEqual(finding(parsed, 'phoneticGuides').examples, ['漢', '山 → やまだ']);
});

test('guides in a table cell, a text box, a footnote and the header are written and located', async () => {
    const parts = [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: p(r('Büro ') + ruby(r('東京'), r('とうきょう'))) }];
    const sectPr = '<w:headerReference w:type="default" r:id="rIdHeader1"/>';
    const { content, parsed } = await convertBody(
        p(r('AÇIKLAMALAR'), '<w:pStyle w:val="Heading1"/>') +
        tbl([p(r('Ad')), p(ruby(r('漢'), r('かん')))]) +
        p(r('Kutulu') + textBox(p(r('Kutu ') + ruby(r('字'), r('じ'))))) +
        p(r('Dipnot') + footnoteRef(1)),
        { styles: HEADING_STYLE, parts, sectPr, footnotes: { 1: p(r('Not ') + ruby(r('山'), r('やま')) + r(' son')) } });

    for (const text of ['東京', '漢', 'Kutu 字', 'Not 山 son']) assert.ok(content.includes(text), text);
    for (const guide of ['とうきょう', 'かん', 'じ', 'やま']) assert.ok(!content.includes(guide), guide);
    const at = example => finding(parsed, 'phoneticGuides').occurrences.filter(o => o.example === example).map(o => o.location);
    assert.deepEqual(at('漢 → かん'), [{ kind: 'cell', table: 1, row: 1, cell: 2, heading: 'AÇIKLAMALAR' }]);
    assert.deepEqual(at('字 → じ'), [{ kind: 'paragraph', paragraph: 2, heading: 'AÇIKLAMALAR' }]);
    assert.deepEqual(at('山 → やま'), [{ kind: 'paragraph', paragraph: 3, heading: 'AÇIKLAMALAR', note: { kind: 'footnote' } }]);
    assert.deepEqual(at('東京 → とうきょう'), [{ kind: 'header' }]);
    assert.equal(finding(parsed, 'phoneticGuides').count, 4);
    // The note's plain text, which its notesMoved example starts with, has the base text once and no guide
    assert.deepEqual(finding(parsed, 'notesMoved').examples, ['Not 山 son']);
});

test('other readers of run text see the base text: links, headings and finding examples', async () => {
    const hyperlink = inner => `<w:hyperlink r:id="rIdLink">${inner}</w:hyperlink>`;
    const { doc, content, parsed } = await convertBody(
        p(r('BAŞLIK ') + ruby(r('漢'), r('かん')), '<w:pStyle w:val="Heading1"/>') +
        p(hyperlink(ruby(r('判例'), r('はんれい')))) +
        p(r('çift ') + ruby(r('字', '<w:dstrike/>'), r('じ'))),
        { styles: HEADING_STYLE, links: { 'document.xml': { rIdLink: 'https://example.org/karar' } } });
    assert.deepEqual(bodyParagraphs(doc, content), ['BAŞLIK 漢', '判例', 'çift 字']);
    assert.deepEqual(finding(parsed, 'hyperlinks').occurrences,
        [{ example: '判例 → example.org/karar', location: { kind: 'paragraph', paragraph: 2, heading: 'BAŞLIK 漢' } }]);
    assert.deepEqual(finding(parsed, 'doubleStrikethrough').occurrences,
        [{ example: 'çift 字', location: { kind: 'paragraph', paragraph: 3, heading: 'BAŞLIK 漢' } }]);
});

test('a guide in deleted runs is neither written nor reported', async () => {
    const { doc, content, parsed } = await convertBody(p(r('Önce') + del(ruby(r('漢'), r('かん'))) + r(' sonra')));
    assert.deepEqual(bodyParagraphs(doc, content), ['Önce sonra']);
    assert.equal(finding(parsed, 'phoneticGuides'), undefined);
});

test('a guide between other content of the same run is written where it stands', async () => {
    // One run: text, a guide, a tab and more text. The run's own text keeps the run's formatting,
    // the base text its own.
    const mixed = '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">önce </w:t>' +
        `<w:ruby><w:rubyPr/><w:rt>${r('かん')}</w:rt><w:rubyBase>${r('漢', '<w:i/>')}</w:rubyBase></w:ruby>` +
        '<w:t xml:space="preserve"> sonra</w:t></w:r>';
    const { doc, content, parsed } = await convertBody(p(mixed) + p(r('Dipnot') + footnoteRef(1)),
        { footnotes: { 1: p(mixed) } });
    assert.deepEqual(bodyParagraphs(doc, content)[0], 'önce 漢 sonra');
    const kan = [...doc.querySelectorAll('elements content[startOffset]')].find(el => textOf(el, content) === '漢');
    assert.equal(kan.getAttribute('italic'), 'true');
    assert.equal(kan.getAttribute('bold'), null);
    const after = [...doc.querySelectorAll('elements content[startOffset]')].find(el => textOf(el, content) === ' sonra');
    assert.equal(after.getAttribute('bold'), 'true');
    // The footnote, written and as plain text
    assert.equal(content.split('漢').length - 1, 2);
    assert.ok(!content.includes('かん'));
    assert.deepEqual(finding(parsed, 'notesMoved').examples, ['önce 漢 sonra']);
    assert.equal(finding(parsed, 'phoneticGuides').count, 2);
});

test('a guide in a hidden run still shows its base text, which has its own formatting', async () => {
    const { doc, content, parsed } = await convertBody(p(r('A ') + ruby(r('漢'), r('かん'), '<w:vanish/>')));
    assert.deepEqual(bodyParagraphs(doc, content), ['A 漢']);
    assert.deepEqual(finding(parsed, 'phoneticGuides').examples, ['漢 → かん']);
});

test('a link whose text holds a guide between other text of one run reads it in place', async () => {
    const linkRun = '<w:r><w:t xml:space="preserve">https://</w:t>' +
        `<w:ruby><w:rubyPr/><w:rt>${r('ex')}</w:rt><w:rubyBase>${r('example')}</w:rubyBase></w:ruby>` +
        '<w:t xml:space="preserve">.org</w:t></w:r>';
    const { doc, content, parsed } = await convertBody(p(`<w:hyperlink r:id="rIdLink">${linkRun}</w:hyperlink>`),
        { links: { 'document.xml': { rIdLink: 'https://example.org' } } });
    assert.deepEqual(bodyParagraphs(doc, content), ['https://example.org']);
    // The text shows the address, so nothing is lost
    assert.equal(finding(parsed, 'hyperlinks'), undefined);
    assert.deepEqual(finding(parsed, 'phoneticGuides').examples, ['example → ex']);
});
