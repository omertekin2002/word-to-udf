/**
 * The editor-validation kit (tools/editor-kit.js): one synthetic sample per open question about
 * the official UYAP editor, built in memory through the real parser and generator. Each sample
 * must hold its probe, checked against its content.xml; every editor check, unverified attribute
 * and unverified value must be written by some sample, and covered by the observation sheet,
 * validation/README.md. Nothing is written to disk.
 */

const { test, before } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const JSZip = require('jszip');
const { JSDOM } = require('jsdom');
const { loadConverter, convert, assertOffsetsInBounds, textOf } = require('./helpers');
const { UNDOCUMENTED_EXCEPTIONS, UNDOCUMENTED_VALUE_EXCEPTIONS } = require('./helpers/vocabulary-exceptions');
const { buildEditorKit, withBodyNewlines, withDocumentedPageNumber, DOCUMENTED_PAGE_NUMBER, kitIndex, SHEET } = require('../tools/editor-kit');

const ROOT = path.resolve(__dirname, '..');
const { DOMParser } = new JSDOM('').window;
const { editorChecks, EDITOR_CHECKS } = loadConverter();

const IDS = ['tabset-origin', 'hanging-indent', 'column-widths', 'table-width', 'utf16-offsets', 'body-newline-a', 'body-newline-b',
    'superscript-strike', 'dash-numbering', 'table-borders', 'header-footer', 'page-background', 'list-numbering', 'list-level-indent',
    'tabs-justified', 'page-number'];
// The samples whose .udf is the generator's output with the kit's own edit
const EDITED = ['body-newline-b', 'page-number'];

let kit;
let samples;
before(async () => {
    kit = await buildEditorKit();
    samples = Object.fromEntries(kit.map(sample => [sample.id, sample]));
});

/** A sample's content.xml, parsed, with its text pool */
function parse(xml) {
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    assert.equal(doc.getElementsByTagName('parsererror').length, 0, 'content.xml must be well-formed');
    return { doc, content: doc.querySelector('template > content').textContent };
}

/** The top-level body paragraphs of a parsed sample, each as its text and the element */
const bodyParagraphs = ({ doc, content }) => [...doc.querySelector('elements').children]
    .filter(el => el.localName === 'paragraph')
    .map(el => ({ el, text: [...el.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join('') }));

/** The <content> runs of a paragraph, as [text, attributes other than the offsets] */
const runsOf = (paragraph, content) => [...paragraph.querySelectorAll('content')].map(run => [textOf(run, content),
    Object.fromEntries([...run.attributes].filter(({ name }) => name !== 'startOffset' && name !== 'length')
        .map(({ name, value }) => [name, value]))]);

test('the kit has one sample per open question, with unique, stable ids', () => {
    assert.deepEqual(kit.map(sample => sample.id), IDS);
    assert.equal(new Set(kit.map(sample => sample.id)).size, kit.length);
});

test('every sample is a .docx and a .udf whose content.xml is the one returned, well-formed, with offsets in bounds', async () => {
    for (const { id, docx, udf, xml } of kit) {
        assert.ok(Buffer.isBuffer(docx) && Buffer.isBuffer(udf), id);
        const archive = await JSZip.loadAsync(udf);
        assert.deepEqual(Object.keys(archive.files), ['content.xml'], id);
        assert.equal(await archive.file('content.xml').async('string'), xml, id);
        const docxArchive = await JSZip.loadAsync(docx);
        assert.ok(docxArchive.file('word/document.xml'), id);
        assertOffsetsInBounds(parse(xml));
    }
});

test('every sample but the edited ones is the unedited conversion of its own .docx', async () => {
    for (const { id, docx, xml } of kit) {
        if (EDITED.includes(id)) continue;
        assert.equal((await convert(docx)).xml, xml, id);
    }
});

test('each sample starts with its name, then what to look for in Turkish, then in English', () => {
    for (const { id, title, lookFor, xml } of kit) {
        for (const text of [title.tr, title.en, lookFor.tr, lookFor.en]) assert.ok(text.trim().length > 20, id);
        const [heading, turkish, english] = bodyParagraphs(parse(xml));
        assert.equal(heading.text, `Örnek ${id}`);
        assert.equal(turkish.text, lookFor.tr, id);
        assert.equal(english.text, lookFor.en, id);
        assert.match(turkish.text, /[çğıöşüİ]/, `${id}: the first line is Turkish`);
        assert.match(english.text, /\b(the|should)\b/, `${id}: the second line is English`);
    }
});

test('tabset-origin: the same 96 pt stop on a line at indent 0 and at 36 pt, between reference marks at 96 and 132 pt', () => {
    const paragraphs = bodyParagraphs(parse(samples['tabset-origin'].xml)).slice(3);
    // The 96 pt stop, then Word's default stops past it (every 36 pt) up to the text width
    const TABSET = '96.0:0:0,108.0:0:0,144.0:0:0,180.0:0:0,216.0:0:0,252.0:0:0,288.0:0:0,324.0:0:0,360.0:0:0,396.0:0:0,432.0:0:0';
    assert.deepEqual(paragraphs.map(({ el, text }) => [text, el.getAttribute('LeftIndent'), el.getAttribute('TabSet')]), [
        ['| ← 96 pt (başvuru / reference)', '96.0', null],
        ['etiket\t|', '0.0', TABSET],
        ['etiket\t|', '36.0', TABSET],
        ['| ← 132 pt (başvuru / reference)', '132.0', null]
    ]);
    for (const { el } of paragraphs.slice(1, 3)) assert.equal(el.querySelectorAll('tab').length, 1);
    assert.equal(paragraphs[1].el.hasAttribute('FirstLineIndent'), false);
});

test('hanging-indent: DAVACI<tab>: at a -72 pt first line from a 72 pt indent, long enough to wrap, beside a 72 pt reference', () => {
    const [probe, reference] = bodyParagraphs(parse(samples['hanging-indent'].xml)).slice(3);
    assert.equal(probe.el.getAttribute('LeftIndent'), '72.0');
    assert.equal(probe.el.getAttribute('FirstLineIndent'), '-72.0');
    assert.ok(Number(probe.el.getAttribute('FirstLineIndent')) < 0);
    assert.match(probe.text, /^DAVACI\t: /);
    assert.ok(probe.text.length > 150, 'long enough to wrap');
    assert.equal(reference.el.getAttribute('LeftIndent'), '72.0');
    assert.equal(reference.el.hasAttribute('FirstLineIndent'), false);
});

test('column-widths: a 2-column table whose columnSpans are 1:3, each cell naming its share', () => {
    const { doc, content } = parse(samples['column-widths'].xml);
    const table = doc.querySelector('elements > table');
    assert.equal(table.getAttribute('columnCount'), '2');
    const [left, right] = table.getAttribute('columnSpans').split(',').map(Number);
    assert.notEqual(left, right);
    assert.equal(right, left * 3);
    const cells = [...table.querySelector('row').children].map(cell => textOf(cell.querySelector('content'), content));
    assert.deepEqual(cells, ['Sol sütun: payı 1/4 (%25)', 'Sağ sütun: payı 3/4 (%75)']);
});

test('table-width: a 240 pt wide table between reference marks at 240 pt, less than half the text width', () => {
    const parsed = parse(samples['table-width'].xml);
    const table = parsed.doc.querySelector('elements > table');
    assert.equal(table.getAttribute('columnSpans'), '120,120');
    const marks = bodyParagraphs(parsed).slice(3);
    assert.deepEqual(marks.map(({ el, text }) => [text, el.getAttribute('LeftIndent')]),
        [['| ← 240 pt (başvuru / reference)', '240.0'], ['| ← 240 pt (başvuru / reference)', '240.0']]);
    // One mark right above the table, one right below it
    assert.deepEqual([table.previousElementSibling, table.nextElementSibling], marks.map(({ el }) => el));
});

test('utf16-offsets: a non-BMP character before a bold run that covers exactly the bold word in UTF-16 units', () => {
    const parsed = parse(samples['utf16-offsets'].xml);
    const [probe, reference] = bodyParagraphs(parsed).slice(3);
    assert.equal(probe.text, '😀 kalın düz metin');
    const bold = probe.el.querySelector('content[bold="true"]');
    const start = Number(bold.getAttribute('startOffset'));
    // The emoji is two UTF-16 units: the pool counts them, and the bold run starts after both
    assert.equal(parsed.content.slice(start - 3, start), '😀 ');
    assert.equal(Number(bold.getAttribute('length')), 'kalın'.length);
    assert.equal(textOf(bold, parsed.content), 'kalın');
    assert.equal(probe.el.querySelectorAll('content[bold="true"]').length, 1);
    // The only character outside the BMP in the sample, and the reference line has none
    assert.equal(parsed.content.match(/[\uD800-\uDBFF][\uDC00-\uDFFF]/g).length, 1);
    assert.equal(textOf(reference.el.querySelector('content[bold="true"]'), parsed.content), 'kalın');
});

test('body-newline-a is what the generator writes: no "\\n" between body paragraphs', () => {
    const { content } = parse(samples['body-newline-a'].xml);
    assert.equal(content.includes('\n'), false);
    assert.deepEqual(bodyParagraphs(parse(samples['body-newline-a'].xml)).slice(3).map(({ text }) => text),
        ['Birinci paragraf.', 'İkinci paragraf (bu sözcük kalın).', 'Üçüncü paragraf.']);
});

test('body-newline-b: B\'s own conversion with exactly one "\\n" between each pair of body paragraphs, the same runs shifted', async () => {
    const { docx, xml } = samples['body-newline-b'];
    const original = parse((await convert(docx)).xml);
    const edited = parse(xml);
    const originals = bodyParagraphs(original);
    const after = bodyParagraphs(edited);
    assert.equal(after.length, originals.length);
    assert.equal(edited.content, originals.map(({ text }) => text).join('\n'));
    assert.equal(edited.content.replace(/\n/g, ''), original.content);
    assert.equal((edited.content.match(/\n/g) || []).length, originals.length - 1);
    // The same paragraphs and the same formatting runs, each covering the same text, shifted by one per earlier break
    after.forEach(({ el }, index) => {
        assert.deepEqual(runsOf(el, edited.content), runsOf(originals[index].el, original.content));
        const first = Number(el.querySelector('content').getAttribute('startOffset'));
        assert.equal(first, Number(originals[index].el.querySelector('content').getAttribute('startOffset')) + index);
    });
    // Everything but the offsets and the pool is unchanged
    const strip = text => text.replace(/startOffset="\d+"/g, '').replace(/<!\[CDATA\[[\s\S]*?\]\]>/, '');
    assert.equal(strip(xml), strip((await convert(docx)).xml));
    // The three probe paragraphs are A's
    const probe = id => {
        const parsed = parse(samples[id].xml);
        return bodyParagraphs(parsed).slice(3).map(({ el, text }) => [text, runsOf(el, parsed.content)]);
    };
    assert.deepEqual(probe('body-newline-b'), probe('body-newline-a'));
});

test('withBodyNewlines refuses anything but consecutive body paragraphs', async () => {
    const withTable = samples['column-widths'].xml;
    assert.throws(() => withBodyNewlines(withTable), /only body paragraphs/);
});

test('superscript-strike: a superscript 2 in m², a superscript footnote mark and struck-through text, each beside a plain reference', () => {
    const { doc, content } = parse(samples['superscript-strike'].xml);
    const [squared, footnote, struck] = bodyParagraphs({ doc, content }).slice(3);
    assert.deepEqual(runsOf(squared.el, content).map(([text, attrs]) => [text, attrs.superscript || null]),
        [['Üst simge: m', null], ['2', 'true'], [' — düz başvuru: m2', null]]);
    assert.deepEqual(runsOf(footnote.el, content).map(([text, attrs]) => [text, attrs.superscript || null]),
        [['Dipnot işareti', null], ['1', 'true'], [' — düz başvuru: Dipnot işareti1', null]]);
    assert.deepEqual(runsOf(struck.el, content).map(([text, attrs]) => [text, attrs.strikethrough || null]),
        [['Üstü çizili: ', null], ['iptal edilen metin', 'true'], [' — düz başvuru: iptal edilen metin', null]]);
    assert.ok(content.includes('1. Örnek dipnot metni.'));
});

test('dash-numbering: a "%1-" list written as NUMBER_TYPE_NUMBER_TRE, labelled with what is expected', () => {
    const paragraphs = bodyParagraphs(parse(samples['dash-numbering'].xml)).slice(3);
    assert.equal(paragraphs[0].text, '1-, 2-, 3- bekleniyor / expected');
    assert.deepEqual(paragraphs.slice(1).map(({ el, text }) => [text, el.getAttribute('NumberType')]), [
        ['Birinci madde', 'NUMBER_TYPE_NUMBER_TRE'],
        ['İkinci madde', 'NUMBER_TYPE_NUMBER_TRE'],
        ['Üçüncü madde', 'NUMBER_TYPE_NUMBER_TRE']
    ]);
});

test('table-borders: a borderless table beside a bordered one with a vertical merge, a gridBefore placeholder and borderSpec', () => {
    const { doc, content } = parse(samples['table-borders'].xml);
    const [borderless, bordered] = doc.querySelectorAll('elements > table');
    assert.equal(borderless.getAttribute('border'), 'borderNone');
    assert.equal(bordered.getAttribute('border'), 'borderCell');
    const rows = [...bordered.children].map(row => [...row.children].map(cell => [
        cell.getAttribute('border'), cell.getAttribute('borderSpec'), textOf(cell.querySelector('content'), content)]));
    assert.deepEqual(rows, [
        [[null, null, 'Sol üst'], [null, null, 'Sağ üst']],
        // the gridBefore placeholder
        [['borderNone', null, ''], [null, null, 'Yalnız sağ hücre; solu boş, çizgisiz yer tutucu']],
        // the vertical merge: its first cell, then the empty continuation, joined by dropping the edge between them
        [[null, null, 'Sol alt'], [null, '11', 'Dikey birleşik (iki satır)']],
        [['borderNone', null, ''], [null, '14', '']],
        // a cell's own borders
        [[null, '6', 'Solu ve üstü çizgisiz'], [null, null, 'Normal hücre']]
    ]);
});

test('header-footer: a header and a footer, each with text and a PNG, and a body that runs past a page break', () => {
    const { doc, content } = parse(samples['header-footer'].xml);
    const children = [...doc.querySelector('elements').children].map(el => el.localName);
    assert.equal(children[0], 'header');
    assert.equal(children.at(-1), 'footer');
    assert.ok(children.includes('page-break'));
    assert.ok(children.indexOf('page-break') < children.lastIndexOf('paragraph'), 'text follows the page break');
    for (const part of ['header', 'footer']) {
        const el = doc.querySelector(`elements > ${part}`);
        assert.match(textOf(el.querySelector('content'), content), part === 'header' ? /^ÜST BİLGİ/ : /^ALT BİLGİ/);
        const image = el.querySelector('image');
        assert.ok(image, `${part} has a picture`);
        const png = Buffer.from(image.getAttribute('imageData'), 'base64');
        assert.deepEqual([...png.subarray(0, 8)], [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
        assert.equal(png.readUInt32BE(16), 32, 'a real PNG header: 32 px wide');
        assert.equal(image.getAttribute('width'), '24');
    }
});

test('page-background: a square behind the text, written as <bgImage> with the margins it leaves, and a body that runs past a page break', () => {
    const { doc } = parse(samples['page-background'].xml);
    const background = doc.querySelector('properties > bgImage');
    assert.deepEqual(['Left', 'Rigt', 'Up', 'Bottom'].map(side => Math.round(Number(background.getAttribute(`bgImage${side}Margin`)))), [100, 100, 300, 147]);
    assert.equal(Buffer.from(background.getAttribute('bgImageData'), 'base64').readUInt32BE(16), 64);
    assert.equal(doc.querySelectorAll('image').length, 0);
    assert.ok(doc.querySelector('elements > page-break'));
});

/** A paragraph's list attributes, null when it has none */
const listAttrs = el => (el.hasAttribute('ListId')
    ? [el.getAttribute('NumberType'), el.getAttribute('ListLevel'), el.getAttribute('ListId')]
    : null);

test('list-numbering: one ListId across both lists of a shared numbering and an unnumbered paragraph, levels "1." and "a)", a separate list apart', async () => {
    const paragraphs = bodyParagraphs(parse(samples['list-numbering'].xml)).slice(3);
    const DOT = 'NUMBER_TYPE_NUMBER_DOT';
    const LETTER = 'NUMBER_TYPE_CHAR_SMALL_PARENTHESIS';
    const separate = paragraphs.at(-1).el.getAttribute('ListId');
    assert.deepEqual(paragraphs.map(({ el, text }) => [text, listAttrs(el)]), [
        ['bir — Word: 1.', [DOT, '0', '1']],
        ['a — Word: a)', [LETTER, '1', '1']],
        ['b — Word: b)', [LETTER, '1', '1']],
        ['iki — Word: 2.', [DOT, '0', '1']],
        ['a — Word: a) (yeni üst madde altında yeniden / restarted under a new parent)', [LETTER, '1', '1']],
        ['Numarasız paragraf; liste sürüyor / unnumbered paragraph; the list goes on', null],
        ['üç — Word: 3. (aynı listenin ikinci w:num\'u / the same list\'s second w:num)', [DOT, '0', '1']],
        ['Ayrı liste / separate list:', null],
        ['ayrı liste — Word: 1.', [DOT, '0', separate]]
    ]);
    assert.notEqual(separate, '1', 'the separate list has its own ListId');
    // The gap holds no list attribute at all
    const gap = paragraphs[5].el;
    for (const name of ['Numbered', 'Bulleted', 'NumberType', 'BulletType', 'ListLevel', 'ListId']) {
        assert.equal(gap.hasAttribute(name), false, name);
    }
    // "üç" comes through the second w:num of the shared abstract numbering, the separate list through its own
    const zip = await JSZip.loadAsync(samples['list-numbering'].docx);
    const xml = await zip.file('word/document.xml').async('string');
    assert.match(xml, /<w:numId w:val="2"\/><\/w:numPr><\/w:pPr><w:r><w:t xml:space="preserve">üç/);
    const numbering = await zip.file('word/numbering.xml').async('string');
    assert.match(numbering, /<w:num w:numId="1"><w:abstractNumId w:val="0"\/><\/w:num><w:num w:numId="2"><w:abstractNumId w:val="0"\/>/);
    assert.match(numbering, /<w:num w:numId="3"><w:abstractNumId w:val="1"\/>/);
});

test('list-level-indent: level 0 and 1 items written at the 36 and 72 pt their levels indent them, one at its own 0, under 36 and 72 pt marks', async () => {
    const paragraphs = bodyParagraphs(parse(samples['list-level-indent'].xml)).slice(3);
    assert.deepEqual(paragraphs.map(({ el, text }) => [text, el.getAttribute('LeftIndent'), el.getAttribute('ListLevel'),
        el.hasAttribute('FirstLineIndent')]), [
        ['| ← 36 pt (başvuru / reference)', '36.0', null, false],
        ['| ← 72 pt (başvuru / reference)', '72.0', null, false],
        ['düzey 0, kendi girintisi yok / level 0, no indent of its own — Word: 36 pt', '36.0', '0', false],
        ['düzey 1, kendi girintisi yok / level 1, no indent of its own — Word: 72 pt', '72.0', '1', false],
        ['düzey 0, paragraf girintisi 0 / level 0, paragraph indent 0 — Word: 0 pt', '0.0', '0', false]
    ]);
    // One list; its levels set the 36 and 72 pt indents in numbering.xml, which the items themselves don't repeat
    assert.equal(new Set(paragraphs.slice(2).map(({ el }) => el.getAttribute('ListId'))).size, 1);
    const zip = await JSZip.loadAsync(samples['list-level-indent'].docx);
    const numbering = await zip.file('word/numbering.xml').async('string');
    assert.match(numbering, /<w:lvl w:ilvl="0">.*?<w:ind w:left="720" w:hanging="360"\/>/);
    assert.match(numbering, /<w:lvl w:ilvl="1">.*?<w:ind w:left="1440" w:hanging="360"\/>/);
});

test('tabs-justified: the same 96 pt stop on a left-aligned line, a justified one and a justified paragraph long enough to wrap, under a 96 pt reference', () => {
    const paragraphs = bodyParagraphs(parse(samples['tabs-justified'].xml)).slice(3);
    assert.equal(paragraphs.length, 4);
    const [reference, left, justified, wrapped] = paragraphs;
    assert.equal(reference.text, '| ← 96 pt (başvuru / reference)');
    assert.equal(reference.el.getAttribute('LeftIndent'), '96.0');
    assert.equal(reference.el.hasAttribute('TabSet'), false);
    assert.deepEqual([left, justified, wrapped].map(({ el, text }) => [text.slice(0, 8), el.getAttribute('Alignment'),
        el.getAttribute('LeftIndent'), el.getAttribute('TabSet').split(',')[0]]), [
        ['etiket\t|', '0', '0.0', '96.0:0:0'],
        ['etiket\t|', '3', '0.0', '96.0:0:0'],
        ['etiket\t|', '3', '0.0', '96.0:0:0']
    ]);
    assert.equal(left.text, 'etiket\t|');
    assert.equal(justified.text, 'etiket\t|');
    // Only the probes differ in alignment: the left-aligned one and the justified ones carry the same stops
    assert.equal(left.el.getAttribute('TabSet'), justified.el.getAttribute('TabSet'));
    assert.equal(left.el.getAttribute('TabSet'), wrapped.el.getAttribute('TabSet'));
    for (const { el } of [left, justified, wrapped]) {
        assert.equal(el.querySelectorAll('tab').length, 1);
        assert.equal(el.hasAttribute('FirstLineIndent'), false);
    }
    assert.match(wrapped.text, /^etiket\t\| /);
    assert.ok(wrapped.text.length > 200, 'long enough to wrap onto several lines');
});

test('page-number: a two-page body and a footer whose PAGE field the converter leaves out, with Docs.md\'s six pageNumber-* attributes added by the kit', async () => {
    const { docx, xml } = samples['page-number'];
    const { doc, content } = parse(xml);
    const children = [...doc.querySelector('elements').children].map(el => el.localName);
    assert.equal(children.at(-1), 'footer');
    assert.equal(children.includes('header'), false);
    assert.equal(children.filter(name => name === 'page-break').length, 1, 'two pages');
    assert.ok(children.indexOf('page-break') < children.lastIndexOf('paragraph'), 'text follows the page break');
    const footer = doc.querySelector('elements > footer');
    // Exactly Docs.md's example attributes, with its values, and no other
    assert.deepEqual([...footer.attributes].map(({ name, value }) => [name, value]), [
        ['pageNumber-spec', 'BSP32_40'],
        ['pageNumber-fontBold', 'false'],
        ['pageNumber-fontItalic', 'false'],
        ['pageNumber-fontFace', 'Arial'],
        ['pageNumber-fontSize', '11'],
        ['pageNumber-color', '-16777216']
    ]);
    assert.deepEqual(DOCUMENTED_PAGE_NUMBER, [...footer.attributes].map(({ name, value }) => [name, value]));
    // The footer text, without the PAGE field's frozen result
    const footerText = [...footer.querySelectorAll('[startOffset]')].map(piece => textOf(piece, content)).join('');
    assert.equal(footerText, 'ALT BİLGİ — sayfa numarası / page number: ');
    // The source footer holds a PAGE field the generator leaves out
    const zip = await JSZip.loadAsync(docx);
    assert.match(await zip.file('word/footer1.xml').async('string'), /<w:fldSimple w:instr=" PAGE ">/);
    // The converter's own output writes no pageNumber-* attribute; the kit's edit changes nothing else
    const converted = (await convert(docx)).xml;
    assert.doesNotMatch(converted, / pageNumber-[a-zA-Z]+="/);
    assert.match(converted, /<footer><paragraph/);
    // The text pool says "<footer>" too; only the element is edited
    assert.ok(content.includes('(<footer>)'));
    assert.equal(xml, withDocumentedPageNumber(converted));
    assert.equal(xml.replace(/ pageNumber-[a-zA-Z]+="[^"]*"/g, ''), converted);
});

test('withDocumentedPageNumber refuses a content.xml without exactly one <footer>', () => {
    assert.throws(() => withDocumentedPageNumber(samples['body-newline-a'].xml), /expected one <footer>, found 0/);
});

test('every editor check is listed for at least one sample', () => {
    const listed = new Set(kit.flatMap(({ xml }) => Array.from(editorChecks(xml), check => check.id)));
    for (const { id } of EDITOR_CHECKS) assert.ok(listed.has(id), `no sample in tools/editor-kit.js needs the "${id}" editor check: add one`);
});

test('every unverified attribute and value the vocabulary test allows is written by at least one sample', () => {
    const docs = kit.map(({ xml }) => parse(xml).doc);
    const written = (element, attribute, value = null) => docs.some(doc => [...doc.getElementsByTagName(element)]
        .some(el => el.hasAttribute(attribute) && (value === null || el.getAttribute(attribute) === value)));
    for (const [element, attributes] of Object.entries(UNDOCUMENTED_EXCEPTIONS)) {
        for (const attribute of attributes) {
            assert.ok(written(element, attribute), `no sample in tools/editor-kit.js writes <${element} ${attribute}>: add one`);
        }
    }
    for (const [name, values] of Object.entries(UNDOCUMENTED_VALUE_EXCEPTIONS)) {
        const [element, attribute] = name.split(' ');
        for (const value of values) {
            assert.ok(written(element, attribute, value), `no sample in tools/editor-kit.js writes <${element} ${attribute}="${value}">: add one`);
        }
    }
});

test('the index lists the converter revision and each sample\'s id, question and what to look for, Turkish first', () => {
    const index = kitIndex(kit, 'abc1234');
    assert.match(index, /Converter revision: abc1234/);
    for (const { id, title, lookFor } of kit) {
        const at = index.indexOf(`== ${id} ==`);
        assert.ok(at >= 0, id);
        const section = index.slice(at);
        const order = [`Soru: ${title.tr}`, `Question: ${title.en}`, `Bakılacak: ${lookFor.tr}`, `Look for: ${lookFor.en}`]
            .map(line => section.indexOf(line));
        assert.ok(order.every(position => position > 0), id);
        assert.deepEqual([...order].sort((a, b) => a - b), order, id);
    }
});

test('the index points to the observation sheet, in Turkish and then English', () => {
    const lines = kitIndex(kit, 'abc1234').split('\n');
    const turkish = lines.findIndex(line => /dönüştürücüde neyi değiştirdiği/.test(line) && line.endsWith(SHEET));
    const english = lines.findIndex(line => /What each outcome changes/.test(line) && line.endsWith(SHEET));
    assert.ok(turkish >= 0 && english === turkish + 1);
    assert.ok(fs.existsSync(path.join(ROOT, SHEET)));
});

// The observation sheet, validation/README.md: one "### `<id>`" section per sample (the body-newline
// pair shares one), each naming its outcomes and inconclusive; every editor check and vocabulary
// exception named in backticks; and the record format's fields
const sheet = fs.readFileSync(path.join(ROOT, SHEET), 'utf8');
const RECORD_FIELDS = ['Örnek / Sample', 'Dönüştürücü sürümü / Converter revision',
    'UYAP Doküman Editörü sürümü / UYAP Document Editor version', 'Tarih / Date', 'Sonuç / Outcome', 'Not / Note'];

/** The sheet's sample sections: the ids in backticks in each "### " heading, and the text up to the next heading */
function sheetSections(text) {
    const parts = text.split(/^### /m).slice(1);
    return parts.map(part => {
        const [heading, ...body] = part.split('\n');
        return { heading, ids: [...heading.matchAll(/`([^`]+)`/g)].map(match => match[1]), body: body.join('\n') };
    }).filter(({ ids }) => ids.length > 0);
}

test('the observation sheet has one section per sample, and none for an id that is not a sample', () => {
    const sections = sheetSections(sheet);
    const named = sections.flatMap(({ ids }) => ids);
    for (const { id } of kit) {
        assert.equal(named.filter(name => name === id).length, 1, `${SHEET} needs one "### \`${id}\`" section`);
    }
    for (const name of named) assert.ok(IDS.includes(name), `${SHEET} has a section for "${name}", which is not a sample`);
    // Only the body-newline pair shares a section
    for (const { ids } of sections) {
        if (ids.length > 1) assert.deepEqual(ids, ['body-newline-a', 'body-newline-b']);
    }
});

test('every section of the observation sheet names its outcomes, inconclusive among them, in both languages', () => {
    for (const { heading, body } of sheetSections(sheet)) {
        const outcomes = [...body.matchAll(/^- `([a-z0-9-]+)` — /gm)].map(match => match[1]);
        assert.ok(outcomes.includes('inconclusive'), heading);
        assert.ok(new Set(outcomes).size >= 3, `${heading}: at least two outcomes and inconclusive`);
        // Each outcome is listed once in Turkish and once in English
        for (const outcome of new Set(outcomes)) assert.equal(outcomes.filter(name => name === outcome).length, 2, `${heading}: ${outcome}`);
        assert.match(body, /\*\*Soru:\*\*/, heading);
        assert.match(body, /\*\*Question:\*\*/, heading);
        assert.ok(body.indexOf('**Soru:**') < body.indexOf('**Question:**'), `${heading}: Turkish first`);
    }
});

test('the observation sheet names every editor check and every vocabulary exception', () => {
    const named = text => sheet.includes(`\`${text}\``);
    for (const { id } of EDITOR_CHECKS) assert.ok(named(id), `${SHEET} doesn't name the "${id}" editor check`);
    for (const [element, attributes] of Object.entries(UNDOCUMENTED_EXCEPTIONS)) {
        for (const attribute of attributes) {
            assert.ok(named(`${element} ${attribute}`), `${SHEET} doesn't name the \`${element} ${attribute}\` exception`);
        }
    }
    for (const [name, values] of Object.entries(UNDOCUMENTED_VALUE_EXCEPTIONS)) {
        for (const value of values) {
            assert.ok(named(`${name}="${value}"`), `${SHEET} doesn't name the \`${name}="${value}"\` exception`);
        }
    }
});

test('the observation sheet gives the record format, with every field in its template', () => {
    assert.match(sheet, /^## Kayıt biçimi \/ Record format$/m);
    const template = sheet.slice(sheet.indexOf('## Kayıt biçimi')).match(/```markdown\n([\s\S]*?)```/);
    assert.ok(template, 'a Markdown template');
    for (const field of RECORD_FIELDS) assert.match(template[1], new RegExp(`^\\| ${field} \\|`, 'm'), field);
});

test('the kit stays out of the page: nothing in index.html or js/ refers to it', () => {
    const files = ['index.html', ...fs.readdirSync(path.join(ROOT, 'js'), { recursive: true })
        .map(name => path.join('js', name)).filter(name => fs.statSync(path.join(ROOT, name)).isFile())];
    for (const file of files) {
        const text = fs.readFileSync(path.join(ROOT, file), 'utf8');
        assert.doesNotMatch(text, /editor-kit|editorKit|EditorKit|OKU-BENI/, file);
    }
});

test('the kit holds invented placeholder content only', () => {
    // Only the placeholder ID and case numbers the fixtures use (decision #13)
    for (const { id, xml } of kit) {
        const { content } = parse(xml);
        for (const digits of content.match(/\d{5,}/g) || []) assert.match(digits, /^0+$/, id);
        assert.doesNotMatch(content, /@|https?:/, id);
    }
});
