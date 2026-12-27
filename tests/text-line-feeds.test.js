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

    // One line feed, as an XML reader would read a carriage return in content.xml
    assert.equal(runs(parsed).map(run => run.text).join(''), 'Ankara 12.\nAsliye');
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

/** Every offset stands: the paragraphs after the first are whole, and content.xml has no carriage return */
const assertUnshifted = ({ doc, content, xml }, first) => {
    assert.deepEqual(bodyParagraphs(doc, content), [first, 'Kalın paragraf', 'Son']);
    assert.equal(xml.includes('\r'), false);
};
const AFTER = p(r('Kalın paragraf', '<w:b/>')) + p(r('Son'));

test('a carriage return at the end of a line is that line\'s own end, and shifts nothing', async () => {
    const br = '<w:r><w:br/></w:r>';
    assertUnshifted(await convertBody(p(r('Birinci satır&#13;') + br + r('İkinci satır')) + AFTER), 'Birinci satır\nİkinci satır');
    assertUnshifted(await convertBody(p('<w:r><w:t xml:space="preserve">Bir&#13;</w:t><w:cr/><w:t>İki</w:t></w:r>') + AFTER), 'Bir\nİki');
    assertUnshifted(await convertBody(p(r('Adres&#13;') + '<w:bookmarkEnd w:id="0"/>') + AFTER), 'Adres');
    assertUnshifted(await convertBody(p(r('Bir&#13;&#10;') + br + r('İki')) + AFTER), 'Bir\nİki');
    // With text after it, over an empty run too, it breaks the line
    assertUnshifted(await convertBody(p(r('Bir&#13;') + '<w:r><w:rPr><w:b/></w:rPr></w:r>' + r('İki')) + AFTER), 'Bir\nİki');
    assertUnshifted(await convertBody(p(r('Bir&#13;&#10;İki')) + AFTER), 'Bir\nİki');
});

test('a carriage return in a header, equation, drop-down or cell shifts nothing', async () => {
    const header = await convertBody(p(r('Gövde')) + AFTER, {
        sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
        parts: [part('header', p(r('Üst&#13;&#10;') + '<w:r><w:br/></w:r>' + r('Bilgi')))]
    });
    assertUnshifted(header, 'Gövde');
    assertUnshifted(await convertBody(p('<m:oMath><m:r><m:t>a&#13;&#10;b</m:t></m:r></m:oMath>' + r(' sonra')) + AFTER), 'a b sonra');
    assertUnshifted(await convertBody(p('<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:ddList><w:listEntry w:val="bir&#13;&#10;iki"/></w:ddList></w:ffData>' +
        '</w:fldChar></w:r><w:r><w:instrText> FORMDROPDOWN </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>') + AFTER), 'bir iki');
    const { doc, content } = await convertBody(tbl([p(r('Adres&#13;')) + p(r('Şehir')), p(r('Telefon'))]) + AFTER);
    assert.deepEqual([...doc.querySelectorAll('cell content')].map(el => textOf(el, content)).filter(text => text.trim()), ['Adres', 'Şehir', 'Telefon']);
    assert.deepEqual(bodyParagraphs(doc, content), ['Kalın paragraf', 'Son']);
});

test('white space at the ends of a w:t counts only with xml:space="preserve", on it or around it', async () => {
    const { doc, content } = await convertBody(
        p(bare('\n      Dava dilekçesidir.\n    ')) +
        p(bare('Sayın ') + bare(' ') + bare('Mahkeme')) +
        p(bare('Sayın') + '<w:r><w:t xml:space="preserve"> </w:t></w:r>' + bare('Mahkeme')) +
        p(bare('\u00A0Av.\u00A0')) +
        `<w:p xml:space="preserve">${bare(' miras ')}<w:r><w:t xml:space="default"> yok </w:t></w:r></w:p>`);
    assert.deepEqual(bodyParagraphs(doc, content), ['Dava dilekçesidir.', 'SayınMahkeme', 'Sayın Mahkeme', '\u00A0Av.\u00A0', ' miras yok']);
});
