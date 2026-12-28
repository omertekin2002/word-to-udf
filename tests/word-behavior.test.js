// Where Word lays a document out differently from what ECMA-376 says, or by a default the standard leaves
// open: Microsoft documents it in [MS-OI29500] and [MS-DOCX], and the converter follows Word
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody } = require('./helpers');

const p = (text, pPr = '', rPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}` +
    `${text.split('\t').map(part => `<w:t xml:space="preserve">${part}</w:t>`).join('<w:tab/>')}</w:r></w:p>`;
const PAGE_BREAK = '<w:br w:type="page"/>';
const pStyle = id => `<w:pStyle w:val="${id}"/>`;
const style = (id, pPr, rPr = '', attributes = '') => `<w:style w:type="paragraph"${attributes} w:styleId="${id}"><w:name w:val="${id}"/>` +
    `<w:pPr>${pPr}</w:pPr><w:rPr>${rPr}</w:rPr></w:style>`;
const normal = (pPr = '', rPr = '') => style('Normal', pPr, rPr, ' w:default="1"');
const characterStyle = (id, rPr) => `<w:style w:type="character" w:styleId="${id}"><w:name w:val="${id}"/><w:rPr>${rPr}</w:rPr></w:style>`;
const tableStyle = (id, inner) => `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/>${inner}</w:style>`;
const compat = inner => ({ settings: `<w:compat>${inner}</w:compat>` });
const compatSetting = (name, value) =>
    `<w:compatSetting w:name="${name}" w:uri="http://schemas.microsoft.com/office/word" w:val="${value}"/>`;

// A table on a grid of 2400-twip columns; a cell is its content or [content, tcPr], a row its cells or { trPr, cells }
const table = (tblPr, rows) => {
    const cellsOf = row => row.cells || row;
    return `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid>${'<w:gridCol w:w="2400"/>'.repeat(cellsOf(rows[0]).length)}</w:tblGrid>` +
        rows.map(row => `<w:tr>${row.before || ''}${cellsOf(row).map(cell => {
            const [content, tcPr = ''] = Array.isArray(cell) ? cell : [cell];
            return `<w:tc><w:tcPr>${tcPr}</w:tcPr>${content.startsWith('<') ? content : p(content)}</w:tc>`;
        }).join('')}</w:tr>`).join('') + '</w:tbl>';
};
const tblStyle = (id, look = '') => `<w:tblStyle w:val="${id}"/><w:tblLook w:val="0000" ${look}/>`;

// The element of the paragraph with a text, and an attribute of its first text
const paragraphOf = ({ doc, content }, text) => [...doc.querySelectorAll('elements paragraph')].find(paragraph =>
    [...paragraph.querySelectorAll('content')].map(el =>
        content.substr(Number(el.getAttribute('startOffset')), Number(el.getAttribute('length')))).join('').includes(text));
const attributeOf = (result, text, name) => paragraphOf(result, text).getAttribute(name);
const runAttribute = (result, text, name) => paragraphOf(result, text).querySelector('content').getAttribute(name);
const codes = result => Array.from(result.parsed.findings, ({ code }) => code);

test('a paragraph style resets a table style\'s bold, and only a character style toggles it', async () => {
    const styles = normal() + style('Kalin', '', '<w:b/>') + style('Ince', '', '<w:b w:val="0"/>') + characterStyle('Guclu', '<w:b/>') +
        tableStyle('Cetvel', '<w:rPr><w:b/></w:rPr>');
    const result = await convertBody(table(tblStyle('Cetvel'), [
        [p('Kalın başlık', pStyle('Kalin')), p('İnce hücre', pStyle('Ince'))],
        [p('Güçlü sözcük', '', '<w:rStyle w:val="Guclu"/>'), p('Üçü de', pStyle('Kalin'), '<w:rStyle w:val="Guclu"/>')]
    ]), { styles });
    assert.deepEqual(['Kalın başlık', 'İnce hücre', 'Güçlü sözcük', 'Üçü de'].map(text => runAttribute(result, text, 'bold')),
        ['true', null, null, null]);
});

test('text hidden by its table style stays hidden when its paragraph style hides it too', async () => {
    const styles = normal() + style('Gizli', '', '<w:vanish/>') + tableStyle('Cetvel', '<w:rPr><w:vanish/></w:rPr>');
    const { content } = await convertBody(p('Açık') + table(tblStyle('Cetvel'), [[p('Saklı metin', pStyle('Gizli')), p('Görünür', '', '<w:vanish w:val="0"/>')]]),
        { styles });
    assert.ok(content.includes('Görünür'));
    assert.ok(!content.includes('Saklı metin'));
});

test('w:specVanish without w:vanish hides no paragraph mark', async () => {
    const mark = inner => `<w:rPr>${inner}</w:rPr>`;
    const result = await convertBody(p('Birinci', mark('<w:specVanish/>')) + p('İkinci') + p('Üçüncü', mark('<w:vanish/><w:specVanish/>')) + p('Dördüncü'),
        { styles: normal() });
    assert.notEqual(paragraphOf(result, 'Birinci'), paragraphOf(result, 'İkinci'));
    assert.equal(paragraphOf(result, 'Üçüncü'), paragraphOf(result, 'Dördüncü'));
});

test('what the styles TableNormal and DefaultParagraphFont hold is ignored', async () => {
    const styles = normal() + tableStyle('TableNormal', '<w:rPr><w:b/></w:rPr>').replace('w:type="table"', 'w:type="table" w:default="1"') +
        characterStyle('DefaultParagraphFont', '<w:i/>');
    const result = await convertBody(p('Metin', '', '<w:rStyle w:val="DefaultParagraphFont"/>') + table('', [['Hücre']]), { styles });
    assert.equal(runAttribute(result, 'Metin', 'italic'), null);
    assert.equal(runAttribute(result, 'Hücre', 'bold'), null);
});

test('the default paragraph style\'s 11 or 12 pt and left alignment give way to a table style\'s, unless the document says otherwise', async () => {
    const styles = normal('<w:jc w:val="left"/>', '<w:sz w:val="24"/>') + style('Kendi', '<w:jc w:val="left"/>', '<w:sz w:val="24"/>') +
        tableStyle('Cetvel', '<w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:sz w:val="18"/></w:rPr>');
    const body = table(tblStyle('Cetvel'), [[p('Olağan'), p('Biçemli', pStyle('Kendi')), p('Doğrudan', '<w:jc w:val="right"/>', '<w:sz w:val="28"/>')]]);
    const looks = result => ['Olağan', 'Biçemli', 'Doğrudan'].map(text => [runAttribute(result, text, 'size'), attributeOf(result, text, 'Alignment')]);
    assert.deepEqual(looks(await convertBody(body, { styles })), [['9', '1'], ['12', '0'], ['14', '2']]);

    const set = compat(compatSetting('overrideTableStyleFontSizeAndJustification', 1));
    assert.deepEqual(looks(await convertBody(body, { styles, ...set })), [['12', '0'], ['12', '0'], ['14', '2']]);

    const small = await convertBody(body, { styles: styles.replace('<w:sz w:val="24"/>', '<w:sz w:val="20"/>') });
    assert.equal(runAttribute(small, 'Olağan', 'size'), '10');
});

test('a tint wins over a shade beside it', async () => {
    const theme = '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Renk">' +
        '<a:accent2><a:srgbClr val="C0504D"/></a:accent2></a:clrScheme></a:themeElements></a:theme>';
    const color = attributes => `<w:color w:val="auto" w:themeColor="accent2" ${attributes}/>`;
    const result = await convertBody(p('İkisi', '', color('w:themeShade="BF" w:themeTint="99"')) + p('Yalnız', '', color('w:themeTint="99"')),
        { styles: normal(), theme });
    assert.notEqual(runAttribute(result, 'Yalnız', 'foreground'), null);
    assert.equal(runAttribute(result, 'İkisi', 'foreground'), runAttribute(result, 'Yalnız', 'foreground'));
});

test('a style is numbered at the level that names it', async () => {
    const level = (ilvl, id, text) => `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="${id}"/><w:lvlText w:val="${text}"/></w:lvl>`;
    const numbering = `<w:abstractNum w:abstractNumId="0">${level(0, 'Bolum', '%1.')}${level(1, 'Madde', '%1.%2.')}</w:abstractNum>` +
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const styles = normal() + style('Bolum', '<w:numPr><w:numId w:val="1"/></w:numPr>') + style('Madde', '<w:numPr><w:numId w:val="1"/></w:numPr>') +
        style('AltMadde', '', '').replace('<w:pPr>', '<w:basedOn w:val="Madde"/><w:pPr>');
    const { content } = await convertBody(p('Konu', pStyle('Bolum')) + p('Birinci', pStyle('Madde')) + p('İkinci', pStyle('AltMadde')) +
        p('Kendi düzeyi', pStyle('Madde') + '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'), { styles, numbering });
    assert.match(content, /1\.\s*Konu\s*1\.1\.\s*Birinci\s*1\.2\.\s*İkinci\s*2\.\s*Kendi düzeyi/);
});

test('a 0 in characters brings back the plain indent under one in characters, and one without a length holds nothing', async () => {
    const styles = normal() + style('Liste', '<w:ind w:firstLine="420" w:firstLineChars="200"/>') +
        style('Dayali', '<w:ind w:firstLine="100"/>').replace('<w:pPr>', '<w:basedOn w:val="Liste"/><w:pPr>') +
        style('Uzunluksuz', '<w:ind w:firstLineChars="200"/>');
    const numbering = '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
        '<w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' +
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const numPr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
    const plain = await convertBody(p('Liste maddesi', numPr), { styles, numbering });
    const result = await convertBody(p('Liste maddesi', pStyle('Liste') + numPr + '<w:ind w:firstLineChars="0"/>') +
        p('Dayalı sıfır', pStyle('Dayali') + '<w:ind w:firstLineChars="0"/>') + p('Dayalı tutulan', pStyle('Dayali')) +
        p('Uzunluğu yok', pStyle('Uzunluksuz') + '<w:ind w:firstLine="567"/>'), { styles, numbering });
    for (const name of ['LeftIndent', 'FirstLineIndent']) {
        assert.equal(attributeOf(result, 'Liste maddesi', name), attributeOf(plain, 'Liste maddesi', name));
    }
    assert.equal(attributeOf(result, 'Dayalı sıfır', 'FirstLineIndent'), '5.0');
    assert.equal(attributeOf(result, 'Dayalı tutulan', 'FirstLineIndent'), '21.0');
    assert.equal(attributeOf(result, 'Uzunluğu yok', 'FirstLineIndent'), '28.4');
});

test('a space in lines and an indent in characters hold against later plain ones', async () => {
    const styles = normal() + style('Satirli', '<w:spacing w:before="156" w:beforeLines="50" w:after="240"/>') +
        style('Girintili', '<w:ind w:left="480" w:leftChars="200" w:right="240"/>');
    const result = await convertBody(p('İlk') + p('Satır birimi', pStyle('Satirli') + '<w:spacing w:before="0" w:after="0"/>') + p('Ara') +
        p('Birim sıfır', pStyle('Satirli') + '<w:spacing w:before="40" w:beforeLines="0"/>') +
        p('Uzunluksuz', '<w:spacing w:beforeLines="100"/>') +
        p('Karakter birimi', pStyle('Girintili') + '<w:ind w:left="0" w:right="0"/>') +
        p('Karakter sıfır', pStyle('Girintili') + '<w:ind w:left="0" w:leftChars="0"/>'), { styles });
    assert.deepEqual(['SpaceAbove', 'SpaceBelow'].map(name => attributeOf(result, 'Satır birimi', name)), ['7.8', null]);
    assert.equal(attributeOf(result, 'Birim sıfır', 'SpaceAbove'), '2.0');
    // 12 pt over the 12 pt already below the paragraph before it
    assert.equal(attributeOf(result, 'Uzunluksuz', 'SpaceAbove'), null);
    assert.deepEqual(['LeftIndent', 'RightIndent'].map(name => attributeOf(result, 'Karakter birimi', name)), ['24.0', '0.0']);
    assert.deepEqual(['LeftIndent', 'RightIndent'].map(name => attributeOf(result, 'Karakter sıfır', name)), ['0.0', '12.0']);
});

test('banded formats need a band size, and a column format\'s vertical alignment goes to its whole rows', async () => {
    const shading = '<w:tcPr><w:shd w:val="clear" w:fill="FFFF00"/></w:tcPr>';
    const band = `<w:tblStylePr w:type="band1Horz">${shading}</w:tblStylePr>`;
    const styles = normal() + tableStyle('Olcusuz', band) + tableStyle('Olculu', `<w:tblPr><w:tblStyleRowBandSize w:val="1"/></w:tblPr>${band}`) +
        tableStyle('Ortali', '<w:tblStylePr w:type="firstCol"><w:tcPr><w:vAlign w:val="center"/></w:tcPr></w:tblStylePr>');
    const { doc } = await convertBody(table(tblStyle('Olcusuz'), [['A', 'B']]) + p('ara') + table(tblStyle('Olculu'), [['A', 'B']]) + p('ara') +
        table(tblStyle('Ortali', 'w:firstColumn="1"'), [['A', 'B']]), { styles });
    const cells = [...doc.querySelectorAll('elements table')].map(element => [...element.querySelectorAll('cell')]);
    const filled = cell => [...cell.attributes].some(({ name }) => /color/i.test(name));
    assert.deepEqual(cells[0].map(filled), [false, false]);
    assert.deepEqual(cells[1].map(filled), [true, true]);
    assert.deepEqual(cells[2].map(cell => cell.getAttribute('align')), ['vcenter', 'vcenter']);
});

test('"nil" cell shading sets none, so the table style\'s stays', async () => {
    const styles = normal() + tableStyle('Dolgulu', '<w:tcPr><w:shd w:val="clear" w:fill="FFFF00"/></w:tcPr>');
    const { doc } = await convertBody(table(tblStyle('Dolgulu'), [['A', ['B', '<w:shd w:val="nil"/>'], ['C', '<w:shd w:val="clear" w:fill="auto"/>']]]), { styles });
    const looks = [...doc.querySelectorAll('cell')].map(cell => [...cell.attributes].filter(({ name }) => /color/i.test(name)).map(({ value }) => value).join());
    assert.equal(looks[1], looks[0]);
    assert.notEqual(looks[0], '');
    assert.equal(looks[2], '');
});

test('a table position Word ignores leaves the table in the text', async () => {
    const floating = attributes => table(`<w:tblpPr ${attributes}/><w:tblW w:w="5000" w:type="pct"/>`,
        [{ before: '<w:trPr><w:tblHeader/></w:trPr>', cells: ['Başlık'] }, ['Satır']]);
    const outcome = async body => {
        const result = await convertBody(p('Önce') + body, { styles: normal() });
        return [result.doc.querySelector('row').getAttribute('rowType'), codes(result).includes('tablePlacement')];
    };
    for (const attributes of ['', 'w:tblpX="0" w:tblpY="0"', 'w:leftFromText="141" w:vertAnchor="page"']) {
        assert.deepEqual(await outcome(floating(attributes)), ['headerRow', false], attributes);
    }
    for (const attributes of ['w:tblpX="1"', 'w:vertAnchor="text"', 'w:horzAnchor="margin"', 'w:tblpXSpec="center"']) {
        assert.deepEqual(await outcome(floating(attributes)), ['dataRow', true], attributes);
    }
});

test('a first row\'s width and indent exceptions are the table\'s, and another row\'s count for nothing', async () => {
    const exceptions = inner => `<w:tblPrEx>${inner}</w:tblPrEx>`;
    const convertRows = (first, second) => convertBody(p('Önce') + table('<w:tblW w:w="9000" w:type="dxa"/>',
        [{ before: first, cells: ['A', 'B'] }, { before: second, cells: ['C', 'D'] }]), { styles: normal() });
    const indent = exceptions('<w:tblInd w:w="1000" w:type="dxa"/>');
    assert.deepEqual(codes(await convertRows(indent, '')).filter(code => code === 'tablePlacement'), ['tablePlacement']);
    assert.ok(!codes(await convertRows('', indent)).includes('tablePlacement'));
});

test('the compatibility options for hanging indents, contextual spacing and page breaks are followed', async () => {
    const hanging = p('Ad:\tVeli', '<w:ind w:left="1000" w:hanging="1000"/>');
    const stops = result => (attributeOf(result, 'Veli', 'TabSet') || '').split(',').map(stop => stop.split(':')[0]);
    assert.ok(stops(await convertBody(hanging, { styles: normal() })).includes('50.0'));
    assert.ok(!stops(await convertBody(hanging, { styles: normal(), ...compat('<w:noTabHangInd/>') })).includes('50.0'));

    const numbering = '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/>' +
        '<w:lvlText w:val="%1-)"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1000" w:hanging="1000"/></w:pPr></w:lvl></w:abstractNum>' +
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
    const item = p('Veli', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>');
    assert.ok(stops(await convertBody(item, { styles: normal(), numbering })).includes('50.0'));
    assert.ok(!stops(await convertBody(item, { styles: normal(), numbering, ...compat('<w:doNotUseIndentAsNumberingTabStop/>') })).includes('50.0'));

    const SPACED = '<w:spacing w:after="200"/><w:contextualSpacing/>';
    const cell = table('', [[p('Bir', SPACED) + p('İki', SPACED)]]);
    const after = result => ['Bir', 'Üç'].map(text => attributeOf(result, text, 'SpaceBelow'));
    const body = cell + p('Üç', SPACED) + p('Dört', SPACED);
    assert.deepEqual(after(await convertBody(body, { styles: normal() })), [null, null]);
    assert.deepEqual(after(await convertBody(body, { styles: normal(), ...compat('<w:allowSpaceOfSameStyleInTable/>') })), ['10.0', null]);

    const broken = p('Önce').replace('</w:r>', `${PAGE_BREAK}</w:r>`) + p('Sonra');
    const count = result => result.doc.querySelectorAll('elements paragraph').length;
    assert.equal(count(await convertBody(broken, { styles: normal() })), 2);
    const split = await convertBody(broken, { styles: normal(), ...compat('<w:splitPgBreakAndParaMark/>') });
    assert.equal(count(split), 3);
    assert.equal(split.doc.querySelector('page-break').nextElementSibling.nextElementSibling, paragraphOf(split, 'Sonra'));
    // A break that ends the document still ends it
    const last = await convertBody(p('Önce').replace('</w:r>', `${PAGE_BREAK}</w:r>`), { styles: normal(), ...compat('<w:splitPgBreakAndParaMark/>') });
    assert.equal(count(last), 1);

    const spaced = p('Önce') + p('Yeni sayfa', '<w:spacing w:before="1000"/>').replace('<w:t ', `${PAGE_BREAK}<w:t `);
    assert.equal(attributeOf(await convertBody(spaced, { styles: normal() }), 'Yeni sayfa', 'SpaceAbove'), '50.0');
    assert.equal(attributeOf(await convertBody(spaced, { styles: normal(), ...compat('<w:suppressSpBfAfterPgBrk/>') }), 'Yeni sayfa', 'SpaceAbove'), null);
});
