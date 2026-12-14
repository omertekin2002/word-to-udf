const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, textOf, findingSummaries } = require('./helpers');

// Word writes a line break as w:br. Templating and mail-merge tools sometimes leave a literal line
// feed inside w:t instead; Word doesn't break the line there, and LibreOffice shows it as a space,
// so it is written as a space. A carriage return (only reachable as &#13;) stays a line break, as
// LibreOffice shows it, and a tab stays a tab.

const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
/** A run whose w:t has no xml:space, as some tools write it */
const bare = text => `<w:r><w:t>${text}</w:t></w:r>`;
const tbl = cells => '<w:tbl><w:tblGrid>' + cells.map(() => '<w:gridCol w:w="4000"/>').join('') + '</w:tblGrid>' +
    `<w:tr>${cells.map(inner => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`).join('')}</w:tr></w:tbl>`;
const part = (kind, inner) => ({
    name: `${kind}1.xml`, root: kind === 'header' ? 'hdr' : 'ftr', type: kind,
    id: `rId${kind === 'header' ? 'Header' : 'Footer'}1`, inner
});
const references = '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:footerReference w:type="default" r:id="rIdFooter1"/>';
const vmlBox = content => '<w:r><w:pict><v:shape style="position:absolute;margin-left:300pt;margin-top:10pt;width:144pt;height:36pt">' +
    `<v:textbox><w:txbxContent>${content}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
const wingdings = '<w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/>';

const COURT = 'Ankara 12. Asliye Hukuk Mahkemesi';

/** Text of each body paragraph (header, footer and table paragraphs excluded) */
const bodyParagraphs = (doc, content) => [...doc.querySelectorAll('elements > paragraph')]
    .map(el => [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join(''));
const texts = (doc, content, selector) => [...doc.querySelectorAll(`${selector} content[startOffset]`)]
    .map(el => textOf(el, content)).join('');
const runs = parsed => JSON.parse(JSON.stringify(parsed.elements[0].runs));

test('a line feed typed inside w:t is written as a space, with and without xml:space="preserve"', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('Ankara 12.\nAsliye Hukuk Mahkemesi')) +
        p(bare('Ankara 12.\n   Asliye')) +
        p(r('Son paragraf')));

    assert.deepEqual(bodyParagraphs(doc, content), [COURT, 'Ankara 12.    Asliye', 'Son paragraf']);
    assert.equal(content.includes('12.\n'), false);
    // One text run, no line break, and nothing reported
    assert.deepEqual(runs(parsed).map(run => run.type), ['text']);
    assert.deepEqual(findingSummaries(parsed.findings), []);
});

test('a line feed typed inside w:t is a space in table cells, headers, footers, footnotes, endnotes and text boxes', async () => {
    const { doc, content } = await convertBody(
        p(r('Dipnotlu') + '<w:r><w:footnoteReference w:id="1"/></w:r>') +
        p(r('Son notlu') + '<w:r><w:endnoteReference w:id="1"/></w:r>') +
        tbl([p(r('a\nb')), p(bare('Davacı\nAli'))]) +
        p(r('Kutu çapası') + vmlBox(p(r('TEDBİR\nTALEPLİDİR')))), {
            sectPr: references,
            parts: [
                part('header', p(r('Av. Ad\nSoyad'))),
                part('footer', p(r('Dosya\nNo: 2026/1')))
            ],
            footnotes: { 1: p(r('Yargıtay\nkararı')) },
            endnotes: { 1: p(bare('Ek\nbelge')) }
        });

    const cells = [...doc.querySelectorAll('cell paragraph')]
        .map(el => [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join(''));
    assert.deepEqual(cells, ['a b', 'Davacı Ali']);
    assert.equal(texts(doc, content, 'header'), 'Av. Ad Soyad');
    assert.equal(texts(doc, content, 'footer'), 'Dosya No: 2026/1');
    for (const shown of ['Yargıtay kararı', 'Ek belge', 'TEDBİR TALEPLİDİR']) assert.ok(content.includes(shown), shown);
    for (const split of ['a\nb', 'Ali\n', 'Ad\nSoyad', 'Dosya\nNo', 'Yargıtay\n', 'Ek\nbelge', 'TEDBİR\n']) {
        assert.equal(content.includes(split), false, JSON.stringify(split));
    }
});

test('a carriage return typed as &#13; is still a line break, and a tab still a tab', async () => {
    const { doc, content, parsed } = await convertBody(p(r('Ankara 12.&#13;Asliye')) + p(r('DAVACI\t: Ali')));

    // The parser keeps the carriage return; content.xml carries it, and an XML reader (this one and
    // the UYAP editor's) reads it back as a line end, a line break
    assert.equal(runs(parsed).map(run => run.text).join(''), 'Ankara 12.\rAsliye');
    assert.deepEqual(bodyParagraphs(doc, content), ['Ankara 12.\nAsliye', 'DAVACI\t: Ali']);
    assert.deepEqual(findingSummaries(parsed.findings), []);
});

test('a line feed in text typed in a symbol font, or under All Caps, is written as a space', async () => {
    const { doc, content, parsed } = await convertBody(
        p(r('þ\nþ', wingdings) + r(' Kabul')) +
        p(r('ankara\nadliyesi', '<w:caps/>')));

    assert.deepEqual(bodyParagraphs(doc, content), ['☑ ☑ Kabul', 'ANKARA ADLİYESİ']);
    // The line feed is a space, not a symbol
    assert.deepEqual(findingSummaries(parsed.findings).find(finding => finding.code === 'symbols').examples, ['Wingdings FE → ☑']);
});

test('a line feed typed in a w:t inside an equation, or in a MACROBUTTON\'s display text, is written as a space', async () => {
    const { doc, content } = await convertBody(
        p(r('Formül: ') + '<m:oMath><m:r><m:t>x=</m:t></m:r><w:r><w:t xml:space="preserve">a\nb</w:t></w:r></m:oMath>') +
        p('<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
            '<w:r><w:instrText xml:space="preserve"> MACROBUTTON NoMacro [Ad\nSoyad] </w:instrText></w:r>' +
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>'));

    assert.deepEqual(bodyParagraphs(doc, content), ['Formül: x=a b', '[Ad Soyad]']);
});

// Finding examples are also shortened (shortExample folds whitespace), so this guards the examples
// as a whole rather than each reader on its own
test('no finding example carries a line feed typed inside w:t', async () => {
    const { content, parsed } = await convertBody(
        p(r('Görünen ') + r('gizli\nnot', '<w:vanish/>')) +
        p('<w:fldSimple w:instr=" HYPERLINK &quot;https://ornek.example/ek&quot; ">' + r('Ek\n1') + '</w:fldSimple>') +
        p('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + r('Sayfa\n1') + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'));

    assert.equal(content.includes('gizli'), false);
    assert.ok(content.includes('Ek 1'), content);
    const findings = findingSummaries(parsed.findings);
    assert.deepEqual(findings.find(finding => finding.code === 'hiddenText').examples, ['gizli not']);
    assert.deepEqual(findings.find(finding => finding.code === 'hyperlinks').examples, ['Ek 1 → ornek.example/ek']);
    const occurrences = JSON.parse(JSON.stringify(parsed.findings)).flatMap(finding => finding.occurrences || []);
    for (const finding of findings) {
        for (const example of finding.examples) assert.equal(example.includes('\n'), false, `${finding.code}: ${example}`);
    }
    for (const { example } of occurrences) assert.equal(String(example || '').includes('\n'), false, example);
});
