const { test } = require('node:test');
const assert = require('node:assert/strict');
const { convertBody, buildDocx, loadConverter, textOf, findingSummaries } = require('./helpers');

const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const style = (type, id, rPr, extra = '', attributes = '') => `<w:style w:type="${type}" w:styleId="${id}"${attributes}><w:name w:val="${id}"/>${extra}<w:rPr>${rPr}</w:rPr></w:style>`;
const argb = hex => String((0xFF000000 | parseInt(hex, 16)) | 0);

/** The attributes of the one <content> holding this text; an attribute it lacks is null */
function attrs({ doc, content }, text, ...names) {
    const found = [...doc.querySelectorAll('content[startOffset]')].filter(el => textOf(el, content) === text);
    assert.equal(found.length, 1, `${JSON.stringify(text)} is held by ${found.length} content elements`);
    return names.map(name => found[0].getAttribute(name));
}
const codes = result => findingSummaries(result.parsed.findings).map(finding => finding.code);

test('text no layer sizes is Word\'s 10 pt when the document has styles: runs, tabs, breaks, blank lines and cells', async () => {
    const styles = '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr></w:rPrDefault></w:docDefaults>' +
        style('paragraph', 'Baslik', '<w:sz w:val="28"/>');
    const result = await convertBody(p(r('gövde') + '<w:r><w:tab/><w:br/></w:r>') + p('') + p(r('başlık'), '<w:pStyle w:val="Baslik"/>') +
        `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${p(r('hücre'))}</w:tc></w:tr></w:tbl>`, { styles });
    assert.deepEqual(attrs(result, 'gövde', 'family', 'size'), ['Arial', '10']);
    assert.deepEqual(attrs(result, 'hücre', 'family', 'size'), ['Arial', '10']);
    assert.deepEqual(attrs(result, 'başlık', 'size'), ['14']);
    const sizes = [...result.doc.querySelectorAll('elements [size]')].map(el => el.getAttribute('size'));
    assert.deepEqual([...new Set(sizes)].sort(), ['10', '14']);
});

test('the last paragraph style marked as default is the default, and Normal is when none is marked', async () => {
    const two = style('paragraph', 'Bir', '<w:sz w:val="28"/>', '', ' w:default="1"') + style('paragraph', 'Iki', '<w:sz w:val="40"/>', '', ' w:default="1"');
    assert.deepEqual(attrs(await convertBody(p(r('metin')), { styles: two }), 'metin', 'size'), ['20']);
    const unmarked = '<w:style w:type="paragraph" w:styleId="Std"><w:name w:val="normal"/><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style>' +
        style('paragraph', 'Diger', '<w:sz w:val="60"/>');
    assert.deepEqual(attrs(await convertBody(p(r('metin')), { styles: unmarked }), 'metin', 'size', 'bold'), ['14', 'true']);
    const none = style('paragraph', 'Ozel', '<w:sz w:val="28"/>');
    assert.deepEqual(attrs(await convertBody(p(r('metin')), { styles: none }), 'metin', 'size'), ['10']);
});

test('Arabic and Hebrew text of a right-to-left run takes the complex-script font, size, bold and italic', async () => {
    const rtl = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Traditional Arabic"/><w:b/><w:sz w:val="24"/><w:szCs w:val="36"/>';
    const styles = style('character', 'Kalin', '<w:bCs/>') + style('paragraph', 'Govde', '<w:bCs/><w:szCs w:val="40"/>');
    const result = await convertBody(
        p(r('مرحبا', `${rtl}<w:rtl/>`) + r('שלום', `${rtl}<w:bCs/><w:iCs/><w:cs/>`)) +
        // Nearly every Turkish run has a w:szCs unlike its w:sz, and it has no say there
        p(r('dilekçe', rtl) + r('Latin', `${rtl}<w:rtl/>`)) +
        // w:bCs toggles between the style levels as w:b does
        p(r('نص', '<w:rStyle w:val="Kalin"/><w:rtl/>') + r('كلمة', '<w:rtl/>'), '<w:pStyle w:val="Govde"/>'), { styles });
    const names = ['family', 'size', 'bold', 'italic'];
    assert.deepEqual(attrs(result, 'مرحبا', ...names), ['Traditional Arabic', '18', null, null]);
    assert.deepEqual(attrs(result, 'שלום', ...names), ['Traditional Arabic', '18', 'true', 'true']);
    assert.deepEqual(attrs(result, 'dilekçe', ...names), ['Arial', '12', 'true', null]);
    assert.deepEqual(attrs(result, 'Latin', ...names), ['Arial', '12', 'true', null]);
    assert.deepEqual(attrs(result, 'نص', ...names), ['Times New Roman', '20', null, null]);
    assert.deepEqual(attrs(result, 'كلمة', ...names), ['Times New Roman', '20', 'true', null]);
});

test('Small Caps are capitals, those of small letters at four fifths of the size; All Caps wins', async () => {
    const result = await convertBody(p(r('Av. Işık 12', '<w:smallCaps/><w:sz w:val="24"/>')) + p(r('Av. ilk', '<w:smallCaps/><w:caps/><w:sz w:val="24"/>')));
    const pieces = [...result.doc.querySelectorAll('elements content')].map(el => [textOf(el, result.content), el.getAttribute('size')]);
    assert.deepEqual(pieces.slice(0, 5), [['A', '12'], ['V', '9.5'], ['. I', '12'], ['ŞIK', '9.5'], [' 12', '12']]);
    assert.deepEqual(attrs(result, 'AV. İLK', 'size'), ['12']);
});

const THEME = `<?xml version="1.0"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T"><a:themeElements><a:clrScheme name="R">
    <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
    <a:dk2><a:srgbClr val="1F3864"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2><a:accent1><a:srgbClr val="808080"/></a:accent1>
    <a:accent2><a:srgbClr val="C00000"/></a:accent2></a:clrScheme></a:themeElements></a:theme>`;

test('a theme color with no color beside it is read from the theme, and a color Word wrote is kept', async () => {
    const result = await convertBody(p(
        r('vurgu', '<w:color w:val="auto" w:themeColor="accent2"/>') + r('kayıtlı', '<w:color w:val="00B050" w:themeColor="accent2"/>') +
        r('koyu', '<w:color w:themeColor="accent1" w:themeShade="80"/>') + r('açık', '<w:color w:val="auto" w:themeColor="accent1" w:themeTint="80"/>') +
        r('metin', '<w:color w:val="auto" w:themeColor="text1"/>') + r('dolgu', '<w:shd w:val="clear" w:color="auto" w:fill="auto" w:themeFill="accent2"/>') +
        r('zemin', '<w:shd w:val="clear" w:themeFill="text2"/>') + r('bilinmeyen', '<w:color w:val="auto" w:themeColor="accent6"/>')), { theme: THEME });
    assert.deepEqual(attrs(result, 'vurgu', 'foreground'), [argb('C00000')]);
    assert.deepEqual(attrs(result, 'kayıtlı', 'foreground'), [argb('00B050')]);
    assert.deepEqual(attrs(result, 'koyu', 'foreground'), [argb('404040')]);
    assert.deepEqual(attrs(result, 'açık', 'foreground'), [argb('BFBFBF')]);
    assert.deepEqual(attrs(result, 'metin', 'foreground'), [null]);
    assert.deepEqual(attrs(result, 'dolgu', 'background'), [argb('C00000')]);
    assert.deepEqual(attrs(result, 'zemin', 'background'), [argb('1F3864')]);
    assert.deepEqual(attrs(result, 'bilinmeyen', 'foreground'), [null]);
    // The settings part can map the text and background names to other colors
    const mapped = await convertBody(p(r('eşlenen', '<w:shd w:val="clear" w:themeFill="background1"/>')),
        { theme: THEME, settings: '<w:clrSchemeMapping w:bg1="dark2" w:t1="light1"/>' });
    assert.deepEqual(attrs(mapped, 'eşlenen', 'background'), [argb('1F3864')]);
});

test('a plain w14:textFill is the text color, and the Word 2010 effects that draw something are reported', async () => {
    const solid = `<w14:textFill ${W14}><w14:solidFill><w14:srgbClr w14:val="FF0000"/></w14:solidFill></w14:textFill>`;
    const filled = await convertBody(p(r('Efekt', `<w:color w:val="000000"/>${solid}`)));
    assert.deepEqual(attrs(filled, 'Efekt', 'foreground'), [argb('FF0000')]);
    assert.deepEqual(codes(filled), []);

    const effects = [
        `<w14:glow ${W14} w14:rad="63500"><w14:srgbClr w14:val="FFFF00"/></w14:glow>`,
        `<w14:reflection ${W14} w14:stA="55000" w14:sx="100000" w14:sy="-90000"/>`,
        `<w14:shadow ${W14} w14:sx="100000" w14:sy="100000"><w14:srgbClr w14:val="000000"><w14:alpha w14:val="60000"/></w14:srgbClr></w14:shadow>`,
        `<w14:textOutline ${W14} w14:w="9525"><w14:solidFill><w14:srgbClr w14:val="FF0000"/></w14:solidFill></w14:textOutline>`,
        `<w14:textFill ${W14}><w14:gradFill/></w14:textFill>`,
        `<w14:props3d ${W14} w14:extrusionH="57150"/>`
    ];
    for (const effect of effects) {
        const result = await convertBody(p(r('parlak', `<w:color w:val="00B050"/>${effect}`)));
        assert.deepEqual(codes(result), ['textEffects'], effect);
        assert.deepEqual(attrs(result, 'parlak', 'foreground'), [argb('00B050')]);
    }
    // What Word writes for no effect at all
    const nothing = `<w14:ligatures ${W14} w14:val="standardContextual"/><w14:textOutline ${W14} w14:w="0"><w14:noFill/></w14:textOutline>` +
        `<w14:glow ${W14} w14:rad="0"/><w14:shadow ${W14} w14:sx="0" w14:sy="0"/><w14:reflection ${W14} w14:stA="0"/><w14:props3d ${W14} w14:extrusionH="0" w14:contourW="0"/>`;
    assert.deepEqual(codes(await convertBody(p(r('düz', nothing)))), []);
});

test('thousands of fields in one paragraph without properties are read in linear time', async () => {
    const field = i => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF a${i} </w:instrText></w:r>` +
        `<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${i}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    // Counted, not timed: how many of the paragraph's children are looked at for its properties
    const converter = loadConverter();
    const parser = new converter.DocxParser();
    let lookups = 0;
    const paragraphStyle = parser.paragraphStyle;
    parser.paragraphStyle = function (pPr) { lookups++; return paragraphStyle.call(this, pPr); };
    await parser.parse(await buildDocx(p(Array.from({ length: 300 }, (_, i) => field(i)).join(''))));
    assert.ok(lookups < 50, `the paragraph's style was looked up ${lookups} times`);
});

test('a list number written as text gets the theme color its level names', async () => {
    const { doc, content } = await convertBody(p(r('Konu'), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'), {
        theme: THEME,
        numbering: '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="MADDE %1:"/>' +
            '<w:rPr><w:color w:val="auto" w:themeColor="accent2"/><w:sz w:val="18"/></w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
    });
    const marker = Array.from(doc.querySelectorAll('elements content')).find(el => content.slice(Number(el.getAttribute('startOffset'))).startsWith('MADDE'));
    assert.equal(marker.getAttribute('foreground'), String(0xFFC00000 | 0));
    // The tab after it has its size, so it doesn't raise the line
    assert.equal(marker.nextElementSibling.localName, 'tab');
    assert.equal(marker.nextElementSibling.getAttribute('size'), '9');
});
