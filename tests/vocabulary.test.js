/**
 * Output vocabulary: the generator writes only the elements and attributes the
 * documented UDF format names. A misspelled or invented name passes every other
 * test and only shows up in the UYAP editor, so this test converts a broad corpus
 * through the real parser and generator and checks every element and attribute
 * name in the output, and every attribute value: against the values the documentation lists
 * (DOCUMENTED_VALUES) or the shape it gives (VALUE_FORMATS: booleans, colors, numbers, TabSet, ...).
 */

const { test } = require('node:test');
const assert = require('node:assert/strict');
const { JSDOM } = require('jsdom');
const { convert, convertBody } = require('./helpers');
const { petitions } = require('./fixtures/petitions');
const { UNDOCUMENTED_EXCEPTIONS, UNDOCUMENTED_VALUE_EXCEPTIONS } = require('./helpers/vocabulary-exceptions');

const { DOMParser } = new JSDOM('').window;

/**
 * Every element the documented format names, with the attributes it names for it, from
 * saidsurucu/UDF-Toolkit Docs.md at commit 15496404:
 * https://github.com/saidsurucu/UDF-Toolkit/blob/15496404cb38ee377ef087cb9b57649c352ed074/Docs.md
 *
 * `written` lists what the generator is meant to write: each must appear somewhere in the
 * corpus output, so the corpus can't quietly stop exercising a branch. `unused` lists what
 * the documentation names but the generator intentionally doesn't write; it is allowed,
 * but not required. An element marked `notWritten` is allowed but not required either.
 *
 * <content> means two things: the CDATA text pool, a child of <template>, and a run of
 * text in a paragraph. The pool is keyed `template > content`; it takes no attributes.
 *
 * Intentionally unused:
 * - <space> (an extra space between <content> elements): nothing in a Word document is converted to it.
 * - <paragraph family size description> (only in the <header> example), SecListTypeLevel1,
 *   <row border height>: not written, the editor's defaults apply.
 *
 * Left out of the allowlist on purpose: the hypothetical ("Varsayımsal") <data> section
 * and <field> element, whose structure the documentation itself only guesses at. The XML
 * declaration's version and encoding aren't checked: the parser doesn't expose them as
 * attributes.
 */
const DOCUMENTED = {
    // "Kök Eleman"
    template: { written: ['format_id'] },
    // "İçerik Bölümü": the CDATA text pool
    'template > content': { written: [] },
    // "İçerik (<content> elemanı)": a run of text
    content: {
        written: ['startOffset', 'length', 'family', 'size', 'bold', 'italic', 'underline', 'foreground', 'background']
    },
    // "Özellikler Bölümü"
    properties: { written: [] },
    pageFormat: {
        written: ['mediaSizeName', 'leftMargin', 'rightMargin', 'topMargin', 'bottomMargin',
            'paperOrientation', 'headerFOffset', 'footerFOffset']
    },
    bgImage: {
        // bgImageRigtMargin is spelled this way in the format
        written: ['bgImageSource', 'bgImageData', 'bgImageBottomMargin', 'bgImageUpMargin',
            'bgImageRigtMargin', 'bgImageLeftMargin']
    },
    // "Elemanlar Bölümü"
    elements: { written: ['resolver'] },
    // "Stiller Bölümü"
    styles: { written: [] },
    style: { written: ['name', 'description', 'family', 'size', 'bold', 'italic', 'foreground', 'FONT_ATTRIBUTE_KEY'] },
    // "Üstbilgi" and "Altbilgi"
    header: { written: [] },
    footer: {
        written: ['pageNumber-spec', 'pageNumber-fontBold', 'pageNumber-fontItalic', 'pageNumber-fontFace',
            'pageNumber-fontSize', 'pageNumber-color']
    },
    // "Paragraf" and "Liste Özellikleri"
    paragraph: {
        written: ['Alignment', 'LeftIndent', 'RightIndent', 'FirstLineIndent', 'LineSpacing', 'SpaceAbove',
            'SpaceBelow', 'TabSet', 'Numbered', 'NumberType', 'Bulleted', 'BulletType', 'ListId', 'ListLevel'],
        unused: ['family', 'size', 'description', 'SecListTypeLevel1']
    },
    // "Resim"
    image: { written: ['imageData', 'startOffset', 'length', 'width', 'height'] },
    // "Sekme"
    tab: { written: ['startOffset', 'length', 'family', 'size'] },
    // "Tablo", "Satır" and "Hücre"
    table: { written: ['tableName', 'columnCount', 'columnSpans', 'border'] },
    row: { written: ['rowName', 'rowType'], unused: ['border', 'height'] },
    cell: { written: ['colspan', 'align', 'fillColor', 'border', 'borderSpec', 'borderStyle', 'borderWidth', 'borderColor'] },
    // "Boşluk"
    space: { notWritten: true, written: [], unused: ['startOffset', 'length'] },
    // "Sayfa Sonu"
    'page-break': { written: [] }
};

// Known exceptions, attribute names and values Docs.md doesn't give: tests/helpers/vocabulary-exceptions.js

const allowed = element => new Set([
    ...(DOCUMENTED[element].written || []),
    ...(DOCUMENTED[element].unused || []),
    ...(UNDOCUMENTED_EXCEPTIONS[element] || [])
]);

// Small documents that together reach every generator branch that writes markup
const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const cell = (text, tcPr = '') => `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ''}${p(r(text))}</w:tc>`;
const PNG = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
const level = (ilvl, numFmt, lvlText) =>
    `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="${numFmt}"/><w:lvlText w:val="${lvlText}"/></w:lvl>`;
const numPr = numId => `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr>`;
const borders = (tag, val, ...edges) =>
    `<w:${tag}>${edges.map(edge => `<w:${edge} w:val="${val}" w:sz="4" w:space="0" w:color="auto"/>`).join('')}</w:${tag}>`;
const ALL_EDGES = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'];
const grid = columns => `<w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(columns)}</w:tblGrid>`;
const picture = rId => '<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    `<pic:pic><pic:blipFill><a:blip r:embed="${rId}"/></pic:blipFill></pic:pic>` +
    '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const drawing = picture('rId_image1');
const footnoteRef = id => `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
// [w:numFmt, w:lvlText, text] of the list levels that write the NumberType and BulletType values
// the other features don't, and a `1-` level (the undocumented NUMBER_TYPE_NUMBER_TRE)
const LIST_TYPES = [
    ['decimal', '%1-', 'NUMBER_TYPE_NUMBER_TRE'],
    ['lowerLetter', '%1.', 'NUMBER_TYPE_CHAR_SMALL_DOT'],
    ['upperLetter', '%1.', 'NUMBER_TYPE_CHAR_BIG_DOT'],
    ['upperLetter', '%1)', 'NUMBER_TYPE_CHAR_BIG_PARENTHESIS'],
    ['lowerRoman', '%1.', 'NUMBER_TYPE_ROMAN_SMALL_DOT'],
    ['lowerRoman', '%1)', 'NUMBER_TYPE_ROMAN_SMALL_PARENTHESIS'],
    ['upperRoman', '%1)', 'NUMBER_TYPE_ROMAN_BIG_PARENTHESIS'],
    ['bullet', '■', 'BULLET_TYPE_RECTANGLE'],
    ['bullet', '➤', 'BULLET_TYPE_ARROW'],
    ['bullet', '◆', 'BULLET_TYPE_DIAMOND'],
    ['bullet', '◊', 'BULLET_TYPE_DIAMOND_2'],
    ['bullet', '▲', 'BULLET_TYPE_TRIANGLE'],
    ['bullet', '□', 'BULLET_TYPE_RECTANGLE_D'],
    // A bullet with no documented BulletType is written as BULLET_TYPE_ELLIPSE
    ['bullet', '-', 'Dash bullet']
];
const part = (kind, inner, rels) => ({
    name: `${kind}1.xml`, root: kind === 'header' ? 'hdr' : 'ftr', type: kind, id: `rId_${kind}1`, inner, rels
});

const FEATURES = [
    {
        // Tracked changes are converted as accepted: inserted text kept, a deleted paragraph and row left out
        name: 'tracked changes',
        body: p(r('Kalan ') + '<w:ins w:id="1" w:author="A"><w:r><w:t>eklenen</w:t></w:r></w:ins>' +
            '<w:del w:id="2" w:author="A"><w:r><w:delText>silinen</w:delText></w:r></w:del>') +
            '<w:p><w:pPr><w:rPr><w:del w:id="3" w:author="A"/></w:rPr></w:pPr>' +
            '<w:del w:id="4" w:author="A"><w:r><w:delText>Silinen paragraf</w:delText></w:r></w:del></w:p>' +
            '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
            '<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' + p(r('Kalan satır')) + '</w:tc></w:tr>' +
            '<w:tr><w:trPr><w:del w:id="5" w:author="A"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' +
            '<w:p><w:del w:id="6" w:author="A"><w:r><w:delText>Silinen satır</w:delText></w:r></w:del></w:p></w:tc></w:tr></w:tbl>'
    },
    {
        // An equation is written as ordinary text in its linear form
        name: 'equation',
        body: p(r('Faiz: ') + '<m:oMath><m:f><m:num><m:r><m:t>A</m:t></m:r></m:num>' +
            '<m:den><m:r><m:t>365</m:t></m:r></m:den></m:f></m:oMath>' + r(' TL'))
    },
    {
        name: 'run formatting',
        body: p(r('Bold', '<w:b/>') + r('Italic', '<w:i/>') + r('Underline', '<w:u w:val="single"/>') +
            r('Strike', '<w:strike/>') + r('Double strike', '<w:dstrike/>') + r('Colour', '<w:color w:val="FF0000"/>') +
            r('m') + r('2', '<w:vertAlign w:val="superscript"/>') + r('H') + r('2', '<w:vertAlign w:val="subscript"/>') +
            r('Highlight', '<w:highlight w:val="yellow"/>') +
            r('Font', '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="28"/>') +
            '<w:r><w:t>Line</w:t><w:br/><w:t>break</w:t></w:r>', '<w:jc w:val="center"/>')
    },
    {
        name: 'paragraph layout, tabs and TabSet',
        body: p(r('Label') + '<w:r><w:tab/></w:r>' + r('Value'),
            '<w:tabs><w:tab w:val="left" w:pos="1985"/></w:tabs>' +
            '<w:spacing w:before="120" w:after="240" w:line="360" w:lineRule="auto"/>' +
            '<w:ind w:left="720" w:right="360" w:firstLine="360"/>') +
            '<w:p/>'
    },
    {
        // Positional tabs (#240): margin- and indent-relative ones written as their own TabSet stops,
        // with a dot leader, and one mixed with a plain tab, which keeps the default stops
        name: 'positional tabs',
        body: p(r('Av. Örnek Hukuk Bürosu') + '<w:r><w:ptab w:relativeTo="margin" w:alignment="center" w:leader="none"/></w:r>' +
            r('Dilekçe') + '<w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="dot"/></w:r>' + r('Sayfa')) +
            p(r('Indented') + '<w:r><w:ptab w:relativeTo="indent" w:alignment="right" w:leader="none"/></w:r>' + r('x'),
                '<w:ind w:left="720" w:right="360"/>') +
            p(r('Mixed') + '<w:r><w:tab/></w:r>' + r('y') + '<w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r>' + r('z'))
    },
    {
        // Indents into the page margin (#238): direct, through a style, and w:start/w:end, in the body
        // and in a table cell. They are written at the margin, so the points check sees no negative indent.
        name: 'negative indents into the page margin',
        body: p(r('T.C. ANKARA 5. ASLİYE HUKUK MAHKEMESİ'), '<w:jc w:val="center"/><w:ind w:left="-567" w:right="-567"/>') +
            p(r('Styled'), '<w:pStyle w:val="Pulled"/>') +
            p(r('Start and end'), '<w:ind w:start="-567" w:end="-200"/>') +
            p(r('First line'), '<w:ind w:left="-567" w:firstLine="1134"/>') +
            '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' +
            p(r('Cell'), '<w:ind w:left="-108" w:right="-108"/>') + '</w:tc></w:tr></w:tbl>',
        options: {
            styles: '<w:style w:type="paragraph" w:styleId="Pulled"><w:name w:val="Pulled"/><w:pPr><w:ind w:left="-284" w:right="-284"/></w:pPr></w:style>'
        }
    },
    {
        // numId 3's abstract numbering isn't in numbering.xml, so its items are numbered 1., 2.; numId 4's level is numFmt none
        name: 'bulleted, numbered, undefined and unnumbered lists',
        body: p(r('Bullet'), numPr(1)) + p(r('Number'), numPr(2)) + p(r('Guessed'), numPr(3)) + p(r('None'), numPr(4)),
        options: {
            numbering: `<w:abstractNum w:abstractNumId="0">${level(0, 'bullet', '•')}</w:abstractNum>` +
                `<w:abstractNum w:abstractNumId="1">${level(0, 'decimal', '%1.')}</w:abstractNum>` +
                `<w:abstractNum w:abstractNumId="2">${level(0, 'none', '')}</w:abstractNum>` +
                '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
                '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>' +
                '<w:num w:numId="3"><w:abstractNumId w:val="9"/></w:num>' +
                '<w:num w:numId="4"><w:abstractNumId w:val="2"/></w:num>'
        }
    },
    {
        // Every other documented NumberType and BulletType, one list each (Docs.md's "Numara
        // Türleri" and "Madde İşareti Türleri" tables), a `1-` list, an undocumented bullet, and
        // a list whose abstract numbering is missing and is numbered 1., 2.
        name: 'every documented number and bullet type',
        body: LIST_TYPES.map(([, , text], i) => p(r(text), numPr(10 + i))).join('') + p(r('Guessed bullet'), numPr(8)),
        options: {
            numbering: LIST_TYPES.map(([format, lvlText], i) =>
                `<w:abstractNum w:abstractNumId="${10 + i}">${level(0, format, lvlText)}</w:abstractNum>`).join('') +
                LIST_TYPES.map((_, i) => `<w:num w:numId="${10 + i}"><w:abstractNumId w:val="${10 + i}"/></w:num>`).join('') +
                '<w:num w:numId="8"><w:abstractNumId w:val="99"/></w:num>'
        }
    },
    {
        // One table per line style, each drawing all its edges in it: the cell writes it as
        // borderStyle ("Hücre"). A single line is Word's default unless it is coloured or wider.
        name: 'tables with solid, dotted and dashed border lines',
        body: [['single', 'FF0000'], ['dotted', 'auto'], ['dashed', 'auto']].map(([val, color]) =>
            '<w:tbl><w:tblPr><w:tblBorders>' +
            ALL_EDGES.map(edge => `<w:${edge} w:val="${val}" w:sz="4" w:space="0" w:color="${color}"/>`).join('') +
            `</w:tblBorders></w:tblPr>${grid(1)}<w:tr>${cell(val)}</w:tr></w:tbl>` + p(r('After the table'))).join('')
    },
    {
        name: 'table with merged, shaded and aligned cells',
        body: `<w:tbl><w:tblPr>${borders('tblBorders', 'single', ...ALL_EDGES)}</w:tblPr>${grid(3)}` +
            '<w:tr>' + cell('Spanned', '<w:gridSpan w:val="2"/>') +
            cell('Merged', '<w:vMerge w:val="restart"/><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>') + '</w:tr>' +
            '<w:tr>' + cell('Centred', '<w:vAlign w:val="center"/>') + cell('Plain') +
            cell('', '<w:vMerge/>') + '</w:tr>' +
            '</w:tbl>' +
            p(r('After the table'))
    },
    {
        // The table draws no edge itself: the first cell draws its top and left (borderSpec 9),
        // and the second cell, sharing no drawn edge with it, has none (border="borderNone")
        name: 'table with partly bordered and unbordered cells',
        body: `<w:tbl><w:tblPr>${borders('tblBorders', 'nil', ...ALL_EDGES)}</w:tblPr>${grid(2)}` +
            `<w:tr>${cell('Top and left', borders('tcBorders', 'single', 'top', 'left'))}${cell('Unbordered')}</w:tr>` +
            '</w:tbl>' + p(r('After the table'))
    },
    {
        // A double red frame and dotted grey grid lines: every cell writes its heaviest line as
        // borderStyle, borderWidth and borderColor
        name: 'table with styled border lines',
        body: '<w:tbl><w:tblPr><w:tblBorders>' +
            ['top', 'left', 'bottom', 'right'].map(edge => `<w:${edge} w:val="double" w:sz="6" w:space="0" w:color="FF0000"/>`).join('') +
            ['insideH', 'insideV'].map(edge => `<w:${edge} w:val="dotted" w:sz="4" w:space="0" w:color="808080"/>`).join('') +
            `</w:tblBorders></w:tblPr>${grid(2)}` +
            `<w:tr>${cell('Frame')}${cell('Lines')}</w:tr></w:tbl>` + p(r('After the table'))
    },
    {
        // No grid (equal column widths), no edges (border="borderNone" on the table), and a cell
        // with no paragraph at all
        name: 'borderless table with no grid and an empty cell',
        body: `<w:tbl><w:tblPr>${borders('tblBorders', 'nil', ...ALL_EDGES)}</w:tblPr>` +
            `<w:tr>${cell('Text')}<w:tc></w:tc></w:tr></w:tbl>` + p(r('After the table'))
    },
    {
        // A <table> inside a <cell>, between the cell's paragraphs ("Hücreler paragraflar ve iç
        // içe tablolar içerebilir"), with its own merged, shaded and partly bordered cells
        name: 'table nested in a table cell',
        body: `<w:tbl><w:tblPr>${borders('tblBorders', 'nil', ...ALL_EDGES)}</w:tblPr>${grid(1)}<w:tr><w:tc>` +
            p(r('Parties')) +
            `<w:tbl><w:tblPr>${borders('tblBorders', 'double', ...ALL_EDGES)}</w:tblPr>${grid(2)}` +
            '<w:tr>' + cell('Claimant', '<w:vMerge w:val="restart"/><w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>') +
            cell('Name', '<w:vAlign w:val="bottom"/>') + '</w:tr>' +
            '<w:tr>' + cell('', '<w:vMerge/>') + cell('Address') + '</w:tr>' +
            '<w:tr>' + cell('Signature', '<w:gridSpan w:val="2"/>') + '</w:tr></w:tbl>' +
            p(r('End of cell')) + '</w:tc></w:tr></w:tbl>' + p(r('After the table'))
    },
    {
        // Its first row repeats at the top of each page (w:tblHeader): Docs.md's rowType="headerRow"
        name: 'table with a repeating header row',
        body: `<w:tbl>${grid(2)}` +
            `<w:tr><w:trPr><w:tblHeader/></w:trPr>${cell('Kalem')}${cell('Tutar')}</w:tr>` +
            `<w:tr>${cell('Asıl alacak')}${cell('1.000 TL')}</w:tr></w:tbl>` + p(r('After the table'))
    },
    {
        name: 'table cell with a tab, a picture and a footnote mark',
        body: `<w:tbl>${grid(1)}<w:tr><w:tc>` +
            p(r('Label') + '<w:r><w:tab/></w:r>' + drawing + r('Noted') + footnoteRef(1)) +
            '</w:tc></w:tr></w:tbl>' + p(r('After the table')),
        options: { media: { 'image1.png': PNG }, footnotes: { 1: p(r('Cell footnote')) } }
    },
    {
        name: 'inline PNG',
        body: p(r('Before') + drawing + r('After')),
        options: { media: { 'image1.png': PNG } }
    },
    {
        name: 'empty document',
        body: ''
    },
    {
        name: 'footnote, endnote and manual page break',
        body: p(r('Noted') + footnoteRef(1)) +
            p(r('Page one') + '<w:r><w:br w:type="page"/></w:r>' + r('Page two') +
                '<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteReference w:id="1"/></w:r>'),
        options: {
            footnotes: { 1: p(r('Footnote text')) },
            endnotes: { 1: p(r('Endnote text')) }
        }
    },
    {
        name: 'formatted two-paragraph footnote and endnote',
        body: p(r('Cited') + footnoteRef(1) +
            '<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteReference w:id="1"/></w:r>'),
        options: {
            footnotes: {
                1: p('<w:r><w:footnoteRef/></w:r>' + r(' ') + r('Court', '<w:b/>') + r(' case', '<w:i/><w:u w:val="single"/>') +
                    '<w:r><w:br/></w:r>' + r('E. 2020/1', '<w:strike/><w:color w:val="1F4E79"/>') + '<w:r><w:tab/></w:r>' +
                    r('K. 2021/2', '<w:highlight w:val="yellow"/><w:rFonts w:ascii="Arial"/><w:sz w:val="18"/>')) +
                    p(r('Second paragraph', '<w:shd w:val="clear" w:fill="FFF2CC"/>')) + p('')
            },
            endnotes: { 1: p('<w:r><w:endnoteRef/></w:r>' + r('Endnote', '<w:b/>')) + p(r('more', '<w:i/>')) }
        }
    },
    {
        // Note paragraphs with their own alignment, indents, spacing, line spacing and tab stops,
        // written with the body's paragraph attributes
        name: 'laid-out footnote and endnote',
        body: p(r('Cited') + footnoteRef(1) +
            '<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteReference w:id="1"/></w:r>'),
        options: {
            footnotes: {
                1: p('<w:r><w:footnoteRef/></w:r>' + r(' ') + r('Justified'), '<w:jc w:val="both"/><w:spacing w:before="120" w:after="240" w:line="360" w:lineRule="auto"/>') +
                    p(r('Hanging') + '<w:r><w:tab/></w:r>' + r('stop'),
                        '<w:jc w:val="center"/><w:ind w:left="720" w:right="360" w:hanging="360"/><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="4000"/></w:tabs>')
            },
            endnotes: { 1: p('<w:r><w:endnoteRef/></w:r>' + r('Endnote'), '<w:jc w:val="right"/><w:ind w:firstLine="284"/>') }
        }
    },
    {
        // The header's logo is an <image> inside <header>, related through the header part's own rels
        name: 'header and footer',
        body: p(r('Body')),
        options: {
            sectPr: '<w:headerReference w:type="default" r:id="rId_header1"/>' +
                '<w:footerReference w:type="default" r:id="rId_footer1"/>' +
                '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>' +
                '<w:pgMar w:top="1418" w:right="1134" w:bottom="1418" w:left="1701" w:header="709" w:footer="709" w:gutter="0"/>',
            parts: [part('header', p(picture('rIdLogo') + r('Header text')), { rIdLogo: 'media/logo.png' }),
                part('footer', p(r('Footer text')) + p('<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>'))],
            files: { 'word/media/logo.png': PNG }
        }
    },
    {
        // A page-sized picture behind the text, in the header, is the page's background (<bgImage>)
        name: 'page background picture',
        body: p(r('Body')),
        options: {
            sectPr: '<w:headerReference w:type="default" r:id="rId_header1"/>',
            parts: [part('header', p(picture('rIdPage').replace('<wp:inline>', '<wp:anchor behindDoc="1">')
                .replace('<wp:extent cx="914400" cy="457200"/>', '<wp:extent cx="7560310" cy="10692130"/><wp:wrapNone/>')
                .replace('</wp:inline>', '</wp:anchor>')), { rIdPage: 'media/page.png' })],
            files: { 'word/media/page.png': PNG }
        }
    }
];

/**
 * Every element and attribute name in a converted document, as [element, attribute|null] pairs
 * @param {Document} doc
 * @returns {Array<[string, string|null]>}
 */
function names(doc) {
    const found = [];
    for (const el of [doc.documentElement, ...doc.documentElement.getElementsByTagName('*')]) {
        const element = el.tagName === 'content' && el.parentNode === doc.documentElement
            ? 'template > content'
            : el.tagName;
        found.push([element, null]);
        for (const attribute of el.attributes) found.push([element, attribute.name]);
    }
    return found;
}

/** Names in a document that are neither documented nor a known exception */
function offenders(doc) {
    const bad = new Set();
    for (const [element, attribute] of names(doc)) {
        if (!Object.hasOwn(DOCUMENTED, element)) {
            bad.add(`<${element}>`);
        } else if (attribute !== null && !allowed(element).has(attribute)) {
            bad.add(`<${element} ${attribute}>`);
        }
    }
    return [...bad];
}

// Convert the corpus once and share it between the tests
const CORPUS = [
    ...petitions.map(petition => ({ name: petition.name, convert: () => petition.build().then(convert) })),
    ...FEATURES.map(feature => ({ name: feature.name, convert: () => convertBody(feature.body, feature.options) }))
];
let converted;
const corpus = () => {
    converted ??= Promise.all(CORPUS.map(async item => ({ name: item.name, ...(await item.convert()) })));
    return converted;
};

for (const item of CORPUS) {
    test(`${item.name}: every element and attribute written is documented or a known exception`, async () => {
        const { doc } = (await corpus()).find(result => result.name === item.name);
        const bad = offenders(doc);
        assert.deepEqual(bad, [],
            `${item.name}: the generator wrote ${bad.join(', ')}, which the documented UDF format ` +
            "(Docs.md at 15496404) doesn't name. Add it to DOCUMENTED with its Docs.md section, " +
            'or stop writing it.');
    });
}

test('the corpus writes every documented element and attribute the generator is meant to write', async () => {
    const seen = new Set();
    for (const { doc } of await corpus()) {
        for (const [element, attribute] of names(doc)) seen.add(attribute === null ? `<${element}>` : `<${element} ${attribute}>`);
    }

    const expected = [];
    for (const [element, { written, notWritten }] of Object.entries(DOCUMENTED)) {
        if (!notWritten) expected.push(`<${element}>`);
        for (const attribute of written) expected.push(`<${element} ${attribute}>`);
    }
    for (const [element, attributes] of Object.entries(UNDOCUMENTED_EXCEPTIONS)) {
        for (const attribute of attributes) expected.push(`<${element} ${attribute}>`);
    }

    const missing = expected.filter(name => !seen.has(name));
    assert.deepEqual(missing, [],
        `the corpus no longer exercises ${missing.join(', ')}: add a feature body that writes it, ` +
        "or move it to `unused` if the generator shouldn't write it");
});

/**
 * The values Docs.md (at 15496404, as above) lists for an attribute, keyed `element attribute`,
 * with the section that lists them. As in DOCUMENTED, `written` are the values the generator is
 * meant to write, each of which the corpus must write somewhere; `unused` are documented values
 * it intentionally doesn't write. To allow a new value, add it here with its Docs.md section, or,
 * if Docs.md doesn't list it, to UNDOCUMENTED_VALUE_EXCEPTIONS (tests/helpers/vocabulary-exceptions.js) with the
 * reason, and cover it with a check in js/editor-checks.js.
 */
const DOCUMENTED_VALUES = {
    // "Altbilgi": the only specification given
    'footer pageNumber-spec': { written: ['BSP32_40'] },
    // "Kök Eleman": format_id is "her zaman 1.8"
    'template format_id': { written: ['1.8'] },
    // "Elemanlar Bölümü"
    'elements resolver': { written: ['hvl-default'] },
    // "<pageFormat> Elemanı": mediaSizeName 1 = A4, the only size documented; paperOrientation
    // 0 = landscape (yatay), 1 = portrait (dikey)
    'pageFormat mediaSizeName': { written: ['1'] },
    'pageFormat paperOrientation': { written: ['0', '1'] },
    // "Paragraf": 0 left, 1 centre, 2 right, 3 justified
    'paragraph Alignment': { written: ['0', '1', '2', '3'] },
    // "Liste Özellikleri", "Numara Türleri"
    'paragraph NumberType': {
        written: ['NUMBER_TYPE_NUMBER_DOT', 'NUMBER_TYPE_NUMBER_PARENTHESIS',
            'NUMBER_TYPE_CHAR_SMALL_DOT', 'NUMBER_TYPE_CHAR_SMALL_PARENTHESIS',
            'NUMBER_TYPE_CHAR_BIG_DOT', 'NUMBER_TYPE_CHAR_BIG_PARENTHESIS',
            'NUMBER_TYPE_ROMAN_SMALL_DOT', 'NUMBER_TYPE_ROMAN_SMALL_PARENTHESIS',
            'NUMBER_TYPE_ROMAN_BIG_DOT', 'NUMBER_TYPE_ROMAN_BIG_PARENTHESIS']
    },
    // "Liste Özellikleri", "Madde İşareti Türleri"
    'paragraph BulletType': {
        written: ['BULLET_TYPE_ELLIPSE', 'BULLET_TYPE_RECTANGLE', 'BULLET_TYPE_ARROW', 'BULLET_TYPE_DIAMOND',
            'BULLET_TYPE_DIAMOND_2', 'BULLET_TYPE_TRIANGLE', 'BULLET_TYPE_RECTANGLE_D']
    },
    // "Resim" and "Sekme": length is "her zaman 1"
    'image length': { written: ['1'] },
    'tab length': { written: ['1'] },
    // "Tablo": a table with edges is borderCell, its cells' borderSpec saying which they draw;
    // borderTable isn't written
    'table border': { written: ['borderCell'], unused: ['borderTable'] },
    // "Satır"
    'row rowType': { written: ['dataRow', 'headerRow'] },
    // "Hücre": a cell takes its table's border unless it draws no edge (borderNone), so
    // borderCell isn't written on a cell; top is the default vertical alignment, so it is left out
    'cell border': { written: ['borderNone'], unused: ['borderCell'] },
    'cell align': { written: ['vcenter', 'bottom'], unused: ['top'] },
    'cell borderStyle': {
        written: ['borderStyle-solid', 'borderStyle-dotted', 'borderStyle-dashed', 'borderStyle-double']
    }
};

/**
 * The shapes Docs.md gives the attributes whose values it doesn't list. Each returns a reason
 * the value is wrong, or null.
 */
const NUMBER = /^\d+(\.\d+)?$/;
const SIGNED_NUMBER = /^-?\d+(\.\d+)?$/;
const FORMATS = {
    // "true"/"false" ("İçerik", "Altbilgi")
    boolean: value => (value === 'true' || value === 'false' ? null : 'not true or false'),
    // "Renk Kodlama Sistemi": a signed 32-bit ARGB integer
    color: value => (/^-?\d+$/.test(value) && Number(value) >= -(2 ** 31) && Number(value) < 2 ** 31
        ? null : 'not a signed 32-bit integer'),
    // A size or distance in points: a finite decimal number, not negative
    points: value => (NUMBER.test(value) ? null : 'not a non-negative decimal number'),
    // A first-line indent may be negative (a hanging indent)
    signedPoints: value => (SIGNED_NUMBER.test(value) ? null : 'not a decimal number'),
    integer: value => (/^\d+$/.test(value) ? null : 'not a non-negative integer'),
    // "Hücre": the edge bits, 1 top, 2 right, 4 bottom, 8 left. The generator writes 0 (no edge)
    // as border="borderNone" and 15 (all four) as no borderSpec, so neither is written here.
    borderSpec: value => (/^\d+$/.test(value) && Number(value) >= 1 && Number(value) <= 14
        ? null : 'not an integer from 1 to 14'),
    // "TabSet formatı": position:alignment:leader stops, comma-separated; alignment 0 left,
    // 1 centre, 2 right, 3 decimal; leader 0 none, 1 dots, 2 dashes
    tabSet: value => (value.split(',').every(stop => /^-?\d+(\.\d+)?:[0-3]:[0-2]$/.test(stop))
        ? null : 'not comma-separated position:alignment:leader stops (a number, 0-3, 0-2)'),
    // "Resim": base64 image data
    base64: value => (value.length > 0 && /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(value)
        ? null : 'not base64'),
    // "Tablo": column widths, comma-separated, in points
    columnSpans: value => (value.split(',').every(span => NUMBER.test(span))
        ? null : 'not comma-separated non-negative decimal numbers')
};

/** The FORMATS check of each attribute Docs.md gives a shape, keyed `element attribute` */
const VALUE_FORMATS = {
    'content bold': 'boolean',
    'content italic': 'boolean',
    'content underline': 'boolean',
    'content strikethrough': 'boolean',
    'content superscript': 'boolean',
    'style bold': 'boolean',
    'style italic': 'boolean',
    'paragraph Numbered': 'boolean',
    'paragraph Bulleted': 'boolean',
    'content foreground': 'color',
    'content background': 'color',
    'style foreground': 'color',
    'footer pageNumber-fontBold': 'boolean',
    'footer pageNumber-fontItalic': 'boolean',
    'footer pageNumber-fontSize': 'integer',
    'footer pageNumber-color': 'color',
    'cell fillColor': 'color',
    'cell borderColor': 'color',
    'content size': 'points',
    'tab size': 'points',
    'style size': 'points',
    'pageFormat leftMargin': 'points',
    'pageFormat rightMargin': 'points',
    'pageFormat topMargin': 'points',
    'pageFormat bottomMargin': 'points',
    'pageFormat headerFOffset': 'points',
    'pageFormat footerFOffset': 'points',
    'bgImage bgImageBottomMargin': 'points',
    'bgImage bgImageUpMargin': 'points',
    'bgImage bgImageRigtMargin': 'points',
    'bgImage bgImageLeftMargin': 'points',
    'paragraph LeftIndent': 'points',
    'paragraph RightIndent': 'points',
    'paragraph SpaceAbove': 'points',
    'paragraph SpaceBelow': 'points',
    'paragraph LineSpacing': 'points',
    'paragraph FirstLineIndent': 'signedPoints',
    'cell borderWidth': 'points',
    'image width': 'points',
    'image height': 'points',
    'content startOffset': 'integer',
    'content length': 'integer',
    'image startOffset': 'integer',
    'tab startOffset': 'integer',
    'paragraph ListLevel': 'integer',
    'table columnCount': 'integer',
    'cell colspan': 'integer',
    'cell borderSpec': 'borderSpec',
    'paragraph TabSet': 'tabSet',
    'image imageData': 'base64',
    'table columnSpans': 'columnSpans'
};

// Attributes whose value is free text: names, font families, the style's Swing font key and the
// list id (the document's own w:numId). Every other attribute written needs a value check above.
const FREE_TEXT = new Set(['content family', 'tab family', 'style family', 'style name', 'style description',
    'style FONT_ATTRIBUTE_KEY', 'table tableName', 'row rowName', 'paragraph ListId',
    'footer pageNumber-fontFace', 'bgImage bgImageSource', 'bgImage bgImageData']);

/** The values an attribute in DOCUMENTED_VALUES may take: documented, or a known exception */
const allowedValues = name => [
    ...DOCUMENTED_VALUES[name].written,
    ...(DOCUMENTED_VALUES[name].unused || []),
    ...(UNDOCUMENTED_VALUE_EXCEPTIONS[name] || [])
];

/**
 * Attribute values in a document that are neither documented nor a known exception, or don't
 * have their documented shape, and tables whose column counts don't add up
 * @param {Document} doc
 * @returns {string[]} One message per offending value, naming the element, attribute and value
 */
function valueOffenders(doc) {
    const bad = [];
    for (const el of [doc.documentElement, ...doc.documentElement.getElementsByTagName('*')]) {
        for (const { name: attribute, value } of el.attributes) {
            const name = `${el.tagName} ${attribute}`;
            const written = `<${el.tagName} ${attribute}="${value.length > 40 ? `${value.slice(0, 40)}…` : value}">`;
            if (Object.hasOwn(DOCUMENTED_VALUES, name)) {
                if (!allowedValues(name).includes(value)) bad.push(`${written}: not one of ${allowedValues(name).join(', ')}`);
            } else if (Object.hasOwn(VALUE_FORMATS, name)) {
                const reason = FORMATS[VALUE_FORMATS[name]](value);
                if (reason) bad.push(`${written}: ${reason}`);
            }
        }
    }

    // "Tablo": columnSpans gives one width per column, and no row spans more columns than the table has
    for (const table of doc.getElementsByTagName('table')) {
        const columns = Number(table.getAttribute('columnCount'));
        const spans = (table.getAttribute('columnSpans') || '').split(',');
        if (spans.length !== columns) {
            bad.push(`<table columnCount="${table.getAttribute('columnCount')}" columnSpans="${table.getAttribute('columnSpans')}">: ` +
                `${spans.length} column widths for ${columns} columns`);
        }
        for (const row of table.children) {
            if (row.tagName !== 'row') continue;
            const used = [...row.children].filter(child => child.tagName === 'cell')
                .reduce((sum, cell) => sum + Number(cell.getAttribute('colspan') || 1), 0);
            if (used > columns) {
                bad.push(`<row rowName="${row.getAttribute('rowName')}">: its cells span ${used} columns of a ${columns}-column table`);
            }
        }
    }
    return bad;
}

for (const item of CORPUS) {
    test(`${item.name}: every value written is documented or a known exception, and has its documented shape`, async () => {
        const { doc } = (await corpus()).find(result => result.name === item.name);
        const bad = [...new Set(valueOffenders(doc))];
        assert.deepEqual(bad, [],
            `${item.name}: the generator wrote ${bad.join('; ')}. Fix the generator, or, if the value is right, ` +
            'add it to DOCUMENTED_VALUES with its Docs.md section (Docs.md at 15496404) or to ' +
            'UNDOCUMENTED_VALUE_EXCEPTIONS with the reason.');
    });
}

test('the corpus writes every documented value the generator is meant to write, and every known value exception', async () => {
    const seen = new Set();
    for (const { doc } of await corpus()) {
        for (const el of [doc.documentElement, ...doc.documentElement.getElementsByTagName('*')]) {
            for (const { name, value } of el.attributes) seen.add(`<${el.tagName} ${name}="${value}">`);
        }
    }

    const expected = [];
    for (const values of [DOCUMENTED_VALUES, UNDOCUMENTED_VALUE_EXCEPTIONS]) {
        for (const [name, entry] of Object.entries(values)) {
            const [element, attribute] = name.split(' ');
            for (const value of Array.isArray(entry) ? entry : entry.written) expected.push(`<${element} ${attribute}="${value}">`);
        }
    }

    const missing = expected.filter(value => !seen.has(value));
    assert.deepEqual(missing, [],
        `the corpus no longer writes ${missing.join(', ')}: add a feature body that writes it, ` +
        "move it to `unused` if the generator shouldn't write it, or drop an exception the generator no longer writes");
});

test('every attribute the corpus writes has a value check, or is free text', async () => {
    const unchecked = new Set();
    for (const { doc } of await corpus()) {
        for (const el of [doc.documentElement, ...doc.documentElement.getElementsByTagName('*')]) {
            for (const { name: attribute } of el.attributes) {
                const name = `${el.tagName} ${attribute}`;
                if (!Object.hasOwn(DOCUMENTED_VALUES, name) && !Object.hasOwn(VALUE_FORMATS, name) && !FREE_TEXT.has(name)) {
                    unchecked.add(`<${name}>`);
                }
            }
        }
    }
    assert.deepEqual([...unchecked], [],
        'add these to DOCUMENTED_VALUES, VALUE_FORMATS or FREE_TEXT, with the Docs.md section that gives their values');
});

test('the value lists are consistent: no exception is documented, and every format check exists', () => {
    for (const [name, values] of Object.entries(UNDOCUMENTED_VALUE_EXCEPTIONS)) {
        assert.ok(Object.hasOwn(DOCUMENTED_VALUES, name), `${name} has value exceptions but no documented values`);
        for (const value of values) {
            assert.ok(!DOCUMENTED_VALUES[name].written.includes(value) && !(DOCUMENTED_VALUES[name].unused || []).includes(value),
                `${name}="${value}" is both documented and an exception`);
        }
    }
    for (const [name, format] of Object.entries(VALUE_FORMATS)) {
        assert.ok(Object.hasOwn(FORMATS, format), `${name}: no format check named ${format}`);
        assert.ok(!Object.hasOwn(DOCUMENTED_VALUES, name), `${name} is in both DOCUMENTED_VALUES and VALUE_FORMATS`);
    }
});

test('the corpus writes a rowType="headerRow" row from the repeating header row feature', async () => {
    const { doc } = (await corpus()).find(result => result.name === 'table with a repeating header row');
    assert.deepEqual([...doc.querySelectorAll('row')].map(row => row.getAttribute('rowType')), ['headerRow', 'dataRow']);
});

test('the corpus writes an <image> inside <header>, as Docs.md\'s Üstbilgi section shows', async () => {
    const { doc } = (await corpus()).find(result => result.name === 'header and footer');
    assert.equal(doc.querySelectorAll('elements > header > paragraph > image').length, 1);
});

test('the vocabulary check names an undocumented element or attribute', () => {
    const doc = new DOMParser().parseFromString(
        '<template format_id="1.8"><content bold="true" /><elements resolver="hvl-default"><paragraph Alignment="0" Shading="1">' +
        '<content startOffset="0" length="1" superscript="true" /><note /></paragraph>' +
        '<table superscript="true" /></elements></template>', 'application/xml');
    assert.deepEqual(offenders(doc),
        ['<template > content bold>', '<paragraph Shading>', '<note>', '<table superscript>']);
});

test('the value check names each kind of bad value', () => {
    const doc = new DOMParser().parseFromString(
        '<template format_id="1.9"><properties><pageFormat mediaSizeName="1" leftMargin="NaN" paperOrientation="1" /></properties>' +
        '<elements resolver="hvl-default">' +
        '<paragraph Alignment="0" LeftIndent="0.0" RightIndent="0.0" FirstLineIndent="-18.0" Bulleted="yes" ' +
        'BulletType="BULLET_TYPE_RECTANGEL" ListId="1" ListLevel="0" TabSet="36.0:0:0,72.0:4:0">' +
        '<content startOffset="0" length="1" family="Arial" size="12" foreground="#FF0000" background="-1" bold="true" />' +
        '<image startOffset="1" length="1" imageData="not base64!" width="72" height="-36" /></paragraph>' +
        '<table tableName="Table" columnCount="2" columnSpans="150,150,150" border="borderCell">' +
        '<row rowName="row1" rowType="dataRow"><cell colspan="2" borderSpec="16" /><cell borderSpec="9" /></row></table>' +
        '</elements></template>', 'application/xml');
    assert.deepEqual(valueOffenders(doc), [
        '<template format_id="1.9">: not one of 1.8',
        '<pageFormat leftMargin="NaN">: not a non-negative decimal number',
        '<paragraph Bulleted="yes">: not true or false',
        '<paragraph BulletType="BULLET_TYPE_RECTANGEL">: not one of ' + allowedValues('paragraph BulletType').join(', '),
        '<paragraph TabSet="36.0:0:0,72.0:4:0">: not comma-separated position:alignment:leader stops (a number, 0-3, 0-2)',
        '<content foreground="#FF0000">: not a signed 32-bit integer',
        '<image imageData="not base64!">: not base64',
        '<image height="-36">: not a non-negative decimal number',
        '<cell borderSpec="16">: not an integer from 1 to 14',
        '<table columnCount="2" columnSpans="150,150,150">: 3 column widths for 2 columns',
        '<row rowName="row1">: its cells span 3 columns of a 2-column table'
    ]);
});
