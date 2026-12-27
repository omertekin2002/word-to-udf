/**
 * The editor-validation kit: one small synthetic sample per question about how the official UYAP
 * Document Editor reads what the generator writes, for whoever opens that editor. Each sample is
 * a .docx built in memory and converted by the real, unmodified parser and generator (the js/
 * scripts the tests load). Its own text says, in Turkish and then English, what to look for, and
 * the possible answers look visibly different.
 *
 *   bun run build:editor-kit
 *
 * writes editor-kit/<id>.docx and editor-kit/<id>.udf for each sample, and editor-kit/OKU-BENI.txt,
 * the index. tests/editor-kit.test.js builds the kit in memory and checks each sample holds its probe.
 * It is developer tooling only: nothing in the page refers to it. Placeholder content only.
 */

'use strict';

const fs = require('node:fs');
const path = require('node:path');
const zlib = require('node:zlib');
const { execFileSync } = require('node:child_process');
const JSZip = require('jszip');
const { JSDOM } = require('jsdom');
const { buildDocx, convert } = require('../tests/helpers');

const ROOT = path.resolve(__dirname, '..');
const OUTPUT_DIR = path.join(ROOT, 'editor-kit');
const INDEX_FILE = 'OKU-BENI.txt';
// The observation sheet: what each outcome means for the converter, and the record format
const SHEET = 'validation/README.md';
const { DOMParser } = new JSDOM('').window;

// WordprocessingML builders
const escapeXml = text => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const r = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>`;
const p = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
const TAB = '<w:r><w:tab/></w:r>';
const PAGE_BREAK = '<w:r><w:br w:type="page"/></w:r>';
const BOLD = '<w:b/>';
// A PAGE field showing Word's last result (1); the converter leaves it out with its result
const PAGE_FIELD = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>';
/**
 * The only page-number attributes the UDF documentation shows: its footer example's, in its order
 * (Docs.md, "Altbilgi, sayfa numarası özellikleri taşıyabilir"). No other pageNumber-spec is documented.
 */
const DOCUMENTED_PAGE_NUMBER = [
    ['pageNumber-spec', 'BSP32_40'],
    ['pageNumber-fontBold', 'false'],
    ['pageNumber-fontItalic', 'false'],
    ['pageNumber-fontFace', 'Arial'],
    ['pageNumber-fontSize', '11'],
    ['pageNumber-color', '-16777216']
];
/** Points to twips */
const twips = points => Math.round(points * 20);
const indent = (left, extra = '') => `<w:ind w:left="${twips(left)}"${extra}/>`;
const leftTab = position => `<w:tabs><w:tab w:val="left" w:pos="${twips(position)}"/></w:tabs>`;
// Justified (both edges), which the generator writes as Alignment="3"
const JUSTIFIED = '<w:jc w:val="both"/>';
const EDGES = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'];
const tableBorders = val => `<w:tblBorders>${EDGES.map(edge => `<w:${edge} w:val="${val}" w:sz="4" w:space="0" w:color="auto"/>`).join('')}</w:tblBorders>`;
const cellBorders = edges => `<w:tcBorders>${Object.entries(edges)
    .map(([edge, val]) => `<w:${edge} w:val="${val}" w:sz="4" w:space="0" w:color="auto"/>`).join('')}</w:tcBorders>`;
/**
 * A table: its properties, grid column widths in twips, and rows, each { trPr, cells: [[text, tcPr]] }
 */
const table = ({ tblPr = '', grid, rows }) => '<w:tbl>' +
    (tblPr ? `<w:tblPr>${tblPr}</w:tblPr>` : '') +
    `<w:tblGrid>${grid.map(width => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>` +
    rows.map(({ trPr = '', cells }) => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}` +
        cells.map(([text, tcPr = '']) => `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ''}${p(text ? r(text) : '')}</w:tc>`).join('') +
        '</w:tr>').join('') +
    '</w:tbl>';
/** An inline picture of the given size in points */
const pictureRun = (relId, width, height) => '<w:r><w:drawing><wp:inline>' +
    `<wp:extent cx="${width * 12700}" cy="${height * 12700}"/>` +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    `<pic:pic><pic:blipFill><a:blip r:embed="${relId}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>` +
    '</wp:inline></w:drawing></w:r>';

/** A run holding a picture behind the text, at a place on the page (points from its top left corner) */
const pictureBehindText = (relId, { left, top, width, height }) => '<w:r><w:drawing><wp:anchor behindDoc="1">' +
    `<wp:positionH relativeFrom="page"><wp:posOffset>${left * 12700}</wp:posOffset></wp:positionH>` +
    `<wp:positionV relativeFrom="page"><wp:posOffset>${top * 12700}</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${width * 12700}" cy="${height * 12700}"/><wp:wrapNone/>` +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    `<pic:pic><pic:blipFill><a:blip r:embed="${relId}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>` +
    '</wp:anchor></w:drawing></w:r>';

/** CRC-32 of a buffer, as PNG chunks use it */
function crc32(bytes) {
    let crc = 0xFFFFFFFF;
    for (const byte of bytes) {
        crc ^= byte;
        for (let bit = 0; bit < 8; bit++) crc = (crc >>> 1) ^ (0xEDB88320 & -(crc & 1));
    }
    return (crc ^ 0xFFFFFFFF) >>> 0;
}

/**
 * A real PNG image: a dark blue square with a light grey frame, so it is easy to spot
 * @param {number} size - Width and height in pixels
 * @returns {Buffer}
 */
function framedSquarePng(size) {
    const chunk = (type, data) => {
        const length = Buffer.alloc(4);
        length.writeUInt32BE(data.length);
        const body = Buffer.concat([Buffer.from(type, 'ascii'), data]);
        const crc = Buffer.alloc(4);
        crc.writeUInt32BE(crc32(body));
        return Buffer.concat([length, body, crc]);
    };
    const header = Buffer.alloc(13);
    header.writeUInt32BE(size, 0);
    header.writeUInt32BE(size, 4);
    header[8] = 8; // bit depth
    header[9] = 2; // RGB
    const rows = [];
    for (let y = 0; y < size; y++) {
        const row = [0]; // filter: none
        for (let x = 0; x < size; x++) {
            const frame = x < 3 || y < 3 || x >= size - 3 || y >= size - 3;
            row.push(...(frame ? [200, 200, 200] : [30, 60, 140]));
        }
        rows.push(Buffer.from(row));
    }
    return Buffer.concat([
        Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]),
        chunk('IHDR', header),
        chunk('IDAT', zlib.deflateSync(Buffer.concat(rows))),
        chunk('IEND', Buffer.alloc(0))
    ]);
}

// A "1-" list (decimal, "%1-"), which the generator writes as NUMBER_TYPE_NUMBER_TRE
const DASH_NUMBERING = '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
    '<w:lvlText w:val="%1-"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
const numPr = (numId, level = 0) => `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${numId}"/></w:numPr>`;
const numbered = text => p(r(text), numPr(1));

/**
 * A list level: decimal or lowerLetter, its level text, and the indent Word gives its paragraphs
 * (left 36 pt per level, a hanging 18 pt) in numbering.xml
 */
const listLevel = (ilvl, format, lvlText) => `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="${format}"/>` +
    `<w:lvlText w:val="${lvlText}"/><w:pPr><w:ind w:left="${twips(36 * (ilvl + 1))}" w:hanging="${twips(18)}"/></w:pPr></w:lvl>`;
// "1." at level 0, "a)" at level 1
const OUTLINE_LEVELS = listLevel(0, 'decimal', '%1.') + listLevel(1, 'lowerLetter', '%2)');
// list-numbering: lists 1 and 2 share abstract numbering 0, so Word counts them as one list (one
// ListId, see DocxParser.groupListItems); list 3 has its own abstract numbering, so its own count
const SHARED_NUMBERING = `<w:abstractNum w:abstractNumId="0">${OUTLINE_LEVELS}</w:abstractNum>` +
    `<w:abstractNum w:abstractNumId="1">${listLevel(0, 'decimal', '%1.')}</w:abstractNum>` +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
    '<w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num>' +
    '<w:num w:numId="3"><w:abstractNumId w:val="1"/></w:num>';
// list-level-indent: one list whose levels set their indent in numbering.xml only
const LEVEL_INDENT_NUMBERING = `<w:abstractNum w:abstractNumId="0">${OUTLINE_LEVELS}</w:abstractNum>` +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';

// The paragraphs body-newline-a and body-newline-b share
const NEWLINE_PROBE = p(r('Birinci paragraf.')) + p(r('İkinci ') + r('paragraf', BOLD) + r(' (bu sözcük kalın).')) +
    p(r('Üçüncü paragraf.'));
const NEWLINE_COMPARE = {
    tr: 'İkisinde de aşağıdaki üç paragraf ayrı satırlarda, aralarında boş satır olmadan ve yalnızca ikincideki ' +
        '"paragraf" sözcüğü kalın görünmeli. A doğru, B boş satırlı veya kaymış görünüyorsa dönüştürücü olduğu gibi kalır. ' +
        'A bitişik veya kaymış, B doğru görünüyorsa paragraf aralarına satır sonu yazılmalıdır. İkisi de doğruysa ikisi de okunuyor; ' +
        'ikisi de bozuksa sonuç belirsizdir.',
    en: 'In both, the three paragraphs below should show on separate lines, with no blank line between them, and only the ' +
        'word "paragraf" in the second one bold. A right and B with blank lines or shifted formatting: keep the converter as it is. ' +
        'A run together or shifted and B right: the generator should write a line break between paragraphs. Both right: both ' +
        'are read. Both wrong: inconclusive.'
};

/**
 * The samples. Each one's body holds its probe; the heading and the two lines saying what to
 * look for are added before it. `derive` edits the content.xml the generator wrote.
 */
const SAMPLES = [
    {
        id: 'tabset-origin',
        title: {
            tr: 'Sekme durağının (TabSet) konumu sayfa kenarından mı, paragraf girintisinden mi ölçülüyor?',
            en: 'Is a tab stop (TabSet) position measured from the page margin or from the paragraph indent?'
        },
        lookFor: {
            tr: 'İki "etiket" satırındaki | işaretlerine bakın; başvuru satırları 96 pt ve 132 pt konumunu gösterir. İkisi de ' +
                '96 pt işaretinin altındaysa eşleme doğrudur, olduğu gibi kalır. Girintili (ikinci) "etiket" satırındaki | 132 pt ' +
                'işaretinin altındaysa konumlar girintiden ölçülüyor. Başka bir yerdeyse sonuç belirsizdir.',
            en: 'Look at the | in the two "etiket" lines; the reference lines mark 96 pt and 132 pt. Both under the 96 pt mark: ' +
                'the mapping is right, keep it. The | of the indented (second) "etiket" line under the 132 pt mark: positions are ' +
                'measured from the indent. Anywhere else: inconclusive.'
        },
        body: () => p(r('| ← 96 pt (başvuru / reference)'), indent(96)) +
            p(r('etiket') + TAB + r('|'), leftTab(96)) +
            p(r('etiket') + TAB + r('|'), leftTab(96) + indent(36)) +
            p(r('| ← 132 pt (başvuru / reference)'), indent(132))
    },
    {
        id: 'hanging-indent',
        title: {
            tr: 'Asılı girinti (eksi FirstLineIndent) Word\'deki gibi gösteriliyor mu?',
            en: 'Is a hanging indent (a negative FirstLineIndent) shown as Word shows it?'
        },
        lookFor: {
            tr: '"DAVACI" sol kenarda başlamalı, ":" 72 pt\'de durmalı ve paragrafın alt satırları, altındaki başvuru ' +
                'paragrafıyla aynı hizada (72 pt) başlamalı. Öyleyse asılı girinti doğru okunuyor. Alt satırlar sol kenara ' +
                'kayıyorsa veya ilk satır da 72 pt\'den başlıyorsa eksi FirstLineIndent okunmuyor. Başka bir şey görünüyorsa ' +
                'sonuç belirsizdir.',
            en: '"DAVACI" should start at the left margin, the ":" should sit at 72 pt, and the wrapped lines should start ' +
                'level with the reference paragraph below it (72 pt). Then the hanging indent is read right. Wrapped lines at ' +
                'the margin, or a first line that also starts at 72 pt: the negative FirstLineIndent is not read. Anything ' +
                'else: inconclusive.'
        },
        body: () => p(r('DAVACI') + TAB + r(': Ad Soyad (T.C. Kimlik No: 00000000000), Örnek Mahallesi Örnek Sokak No: 0, ' +
            'Örnek İlçe / Örnek İl adresinde oturur; bu satır sayfa genişliğini aşacak kadar uzundur ve alt satıra kaymalıdır.'),
        indent(72, ` w:hanging="${twips(72)}"`)) +
            p(r('Başvuru paragrafı / reference paragraph: sol girinti 72 pt, ilk satır girintisi yok. Bu paragrafın satırları ' +
                'yukarıdaki paragrafın alt satırlarıyla aynı hizada başlamalıdır.'), indent(72))
    },
    {
        id: 'column-widths',
        title: {
            tr: 'Tablo sütun genişlikleri (columnSpans) korunuyor mu?',
            en: 'Are table column widths (columnSpans) kept?'
        },
        lookFor: {
            tr: 'Tablonun sol sütunu dar (genişliğin dörtte biri), sağ sütunu geniş (dörtte üçü) olmalı, 1:3 oranında. ' +
                'Öyleyse columnSpans okunuyor. Sütunlar eşit genişlikteyse okunmuyor. Başka bir oran görünüyorsa sonuç belirsizdir.',
            en: 'The left column should be narrow (a quarter of the width) and the right one wide (three quarters), 1:3. Then ' +
                'columnSpans is read. Equal columns: it is not read. Any other ratio: inconclusive.'
        },
        body: () => table({
            tblPr: tableBorders('single'),
            grid: [twips(110), twips(330)],
            rows: [
                { cells: [['Sol sütun: payı 1/4 (%25)'], ['Sağ sütun: payı 3/4 (%75)']] },
                { cells: [['Left column: 1/4 share'], ['Right column: 3/4 share']] }
            ]
        })
    },
    {
        id: 'table-width',
        title: {
            tr: 'Dar tablo kendi genişliğinde mi (columnSpans nokta olarak), yoksa sayfaya yayılarak mı gösteriliyor?',
            en: 'Is a narrow table shown at its own width (columnSpans as points) or stretched across the page?'
        },
        lookFor: {
            tr: 'Tablonun sağ kenarı, üstündeki ve altındaki "|" işaretleriyle (240 pt) aynı hizada olmalı. Öyleyse columnSpans ' +
                'nokta olarak okunuyor. Tablo sağ kenar boşluğuna kadar uzanıyorsa columnSpans yalnızca pay olarak okunuyor. ' +
                'Başka bir genişlik görünüyorsa sonuç belirsizdir.',
            en: 'The table\'s right edge should be level with the "|" marks above and below it (240 pt). Then columnSpans is ' +
                'read as points. A table that reaches the right margin: columnSpans is read only as shares. Any other width: ' +
                'inconclusive.'
        },
        body: () => {
            const mark = p(r('| ← 240 pt (başvuru / reference)'), indent(240));
            return mark + table({
                tblPr: tableBorders('single'),
                grid: [twips(120), twips(120)],
                rows: [{ cells: [['Sol / left: 120 pt'], ['Sağ / right: 120 pt']] }]
            }) + mark;
        }
    },
    {
        id: 'utf16-offsets',
        title: {
            tr: 'Biçim konumları (startOffset, length) UTF-16 birimiyle mi sayılıyor?',
            en: 'Are formatting offsets (startOffset, length) counted in UTF-16 units?'
        },
        lookFor: {
            tr: 'Gülen yüz (emoji) ile başlayan satırda yalnızca "kalın" sözcüğü kalın olmalı, altındaki başvuru satırında ' +
                'olduğu gibi. Öyleyse konumlar UTF-16 birimiyle sayılıyor ve doğru. Kalınlık bir harf sağa kaymışsa ("alın ") ' +
                'konumlar karakter olarak sayılıyor. Başka bir şey görünüyorsa sonuç belirsizdir.',
            en: 'In the line that starts with a smiling face (an emoji), only the word "kalın" should be bold, as in the ' +
                'reference line below it. Then offsets are counted in UTF-16 units, as written. Bold shifted one letter to the ' +
                'right ("alın "): offsets are counted in characters. Anything else: inconclusive.'
        },
        body: () => p(r('😀 ') + r('kalın', BOLD) + r(' düz metin')) +
            p(r('Başvuru: ') + r('kalın', BOLD) + r(' düz metin'))
    },
    {
        id: 'body-newline-a',
        title: {
            tr: 'Gövde paragrafları arasında metinde satır sonu (\\n) olmadan paragraflar doğru ayrılıyor mu? (A: dönüştürücünün yazdığı)',
            en: 'Are body paragraphs separated right without a line break (\\n) between them in the text? (A: what the converter writes)'
        },
        lookFor: {
            tr: 'Bu dosya dönüştürücünün bugün yazdığı biçimdir: paragraflar arasında metinde satır sonu yoktur. ' +
                'body-newline-b ile karşılaştırın. ' + NEWLINE_COMPARE.tr,
            en: 'This file is what the converter writes today: no line break between paragraphs in the text. Compare it with ' +
                'body-newline-b. ' + NEWLINE_COMPARE.en
        },
        body: () => NEWLINE_PROBE
    },
    {
        id: 'body-newline-b',
        title: {
            tr: 'Gövde paragrafları arasında metinde satır sonu (\\n) olunca paragraflar doğru ayrılıyor mu? (B: kit tarafından değiştirilmiş)',
            en: 'Are body paragraphs separated right with a line break (\\n) between them in the text? (B: edited by the kit)'
        },
        lookFor: {
            tr: 'Bu dosya, dönüştürücünün çıktısına her paragraf arasında metinde bir satır sonu eklenip sonraki biçim ' +
                'konumları kaydırılarak elde edildi. body-newline-a ile karşılaştırın. ' + NEWLINE_COMPARE.tr,
            en: 'This file is the converter\'s output with a line break added to the text between every two paragraphs and ' +
                'every later offset shifted. Compare it with body-newline-a. ' + NEWLINE_COMPARE.en
        },
        body: () => NEWLINE_PROBE,
        derive: withBodyNewlines
    },
    {
        id: 'superscript-strike',
        title: {
            tr: 'Belgelenmemiş superscript ve strikethrough öznitelikleri okunuyor mu?',
            en: 'Are the undocumented superscript and strikethrough attributes read?'
        },
        lookFor: {
            tr: 'Her satırda, tirenin solundaki örnek ile sağındaki düz başvuru farklı görünmeli: "m2"deki 2 küçük ve yukarıda ' +
                '(m²), dipnot işareti 1 küçük ve yukarıda, "iptal edilen metin" üstü çizili. Öyleyse öznitelik okunuyor. ' +
                'Düz başvurudan farkı yoksa o öznitelik okunmuyor. Başka bir şey görünüyorsa sonuç belirsizdir.',
            en: 'On each line, the sample left of the dash and the plain reference right of it should look different: the 2 ' +
                'of "m2" small and raised (m²), footnote mark 1 small and raised, "iptal edilen metin" struck through. Then the ' +
                'attribute is read. No difference from the plain reference: it is not read. Anything else: inconclusive.'
        },
        body: () => p(r('Üst simge: m') + r('2', '<w:vertAlign w:val="superscript"/>') + r(' — düz başvuru: m2')) +
            p(r('Dipnot işareti') + '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>' +
                r(' — düz başvuru: Dipnot işareti1')) +
            p(r('Üstü çizili: ') + r('iptal edilen metin', '<w:strike/>') + r(' — düz başvuru: iptal edilen metin')),
        options: () => ({ footnotes: { 1: p(r('Örnek dipnot metni.')) } })
    },
    {
        id: 'dash-numbering',
        title: {
            tr: 'Belgelenmemiş NUMBER_TYPE_NUMBER_TRE numara türü "1-" olarak gösteriliyor mu?',
            en: 'Is the undocumented NUMBER_TYPE_NUMBER_TRE number type shown as "1-"?'
        },
        lookFor: {
            tr: 'Listenin numaraları "1-, 2-, 3-" olmalı. Öyleyse NUMBER_TYPE_NUMBER_TRE doğru okunuyor. "1., 2., 3." gibi başka ' +
                'bir biçim görünüyorsa başka bir tür olarak okunuyor; hangisi olduğunu yazın. Numara hiç yoksa okunmuyor.',
            en: 'The list should be numbered "1-, 2-, 3-". Then NUMBER_TYPE_NUMBER_TRE is read right. Another style such as ' +
                '"1., 2., 3.": it is read as another type; note which. No numbers at all: it is not read.'
        },
        body: () => p(r('1-, 2-, 3- bekleniyor / expected')) +
            numbered('Birinci madde') + numbered('İkinci madde') + numbered('Üçüncü madde'),
        options: () => ({ numbering: DASH_NUMBERING })
    },
    {
        id: 'table-borders',
        title: {
            tr: 'Kenarlıksız tablo (border="borderNone"), dikey birleştirme, boş yer tutucu hücre ve hücre kenarlıkları (borderSpec) doğru gösteriliyor mu?',
            en: 'Are a borderless table (border="borderNone"), a vertical merge, an empty placeholder cell and cell borders (borderSpec) shown right?'
        },
        lookFor: {
            tr: 'Üstteki tabloda hiç çizgi görünmemeli; çizgi varsa table border="borderNone" okunmuyor. Alttaki tabloda: ' +
                'ikinci satırın solundaki boş hücrenin çizgisi olmamalı (cell border="borderNone"); "Dikey birleşik" hücresi iki ' +
                'satır boyunca tek hücre gibi, arasında yatay çizgi olmadan görünmeli (borderSpec); son satırdaki "Solu ve üstü ' +
                'çizgisiz" hücrenin yalnızca sağ ve alt çizgisi olmalı (borderSpec). Farklı görünen her noktayı yazın; başka bir şey görünüyorsa ' +
                'sonuç belirsizdir.',
            en: 'The upper table should show no lines at all; lines mean table border="borderNone" is not read. In the lower ' +
                'table: the empty cell left of the second row should have no lines (cell border="borderNone"); the "Dikey ' +
                'birleşik" cell should look like one cell across two rows, with no line across it (borderSpec); the "Solu ve üstü ' +
                'çizgisiz" cell in the last row should show only its right and bottom lines (borderSpec). Note each point that looks different; anything ' +
                'else: inconclusive.'
        },
        body: () => p(r('Kenarlıksız tablo / borderless table:')) +
            table({
                tblPr: tableBorders('nil'),
                grid: [twips(240), twips(240)],
                rows: [{ cells: [['Sol hücre, çizgisiz'], ['Sağ hücre, çizgisiz']] }]
            }) +
            p(r('Kenarlıklı tablo / bordered table:')) +
            table({
                tblPr: tableBorders('single'),
                grid: [twips(240), twips(240)],
                rows: [
                    { cells: [['Sol üst'], ['Sağ üst']] },
                    { trPr: '<w:gridBefore w:val="1"/>', cells: [['Yalnız sağ hücre; solu boş, çizgisiz yer tutucu']] },
                    { cells: [['Sol alt'], ['Dikey birleşik (iki satır)', '<w:vMerge w:val="restart"/>']] },
                    { trPr: '<w:gridBefore w:val="1"/>', cells: [['', '<w:vMerge/>']] },
                    {
                        cells: [['Solu ve üstü çizgisiz', cellBorders({ top: 'nil', left: 'nil' })],
                            ['Normal hücre']]
                    }
                ]
            })
    },
    {
        id: 'header-footer',
        title: {
            tr: 'Üst bilgi ve alt bilgi, yazıları ve resimleriyle her sayfada gösteriliyor mu?',
            en: 'Are the header and footer, with their text and pictures, shown on every page?'
        },
        lookFor: {
            tr: 'Belge iki sayfadır. Üst bilgi ("ÜST BİLGİ") ve alt bilgi ("ALT BİLGİ"), her biri yazısı ve küçük mavi kare ' +
                'resmiyle, hem 1. hem 2. sayfada görünmeli. Öyleyse doğru okunuyor. Yalnızca 1. sayfada görünüyorsa, hiç ' +
                'görünmüyorsa ya da resim eksikse ne gördüğünüzü yazın; başka bir şey görünüyorsa sonuç belirsizdir.',
            en: 'The document has two pages. The header ("ÜST BİLGİ") and footer ("ALT BİLGİ"), each with its text and a small ' +
                'blue square picture, should show on both page 1 and page 2. Then they are read right. Only on page 1, not at ' +
                'all, or without the picture: note what you see. Anything else: inconclusive.'
        },
        body: () => p(r('1. sayfa / page 1. Sonraki sayfaya geçmek için sayfa sonu / page break follows.')) +
            p(PAGE_BREAK) +
            p(r('2. sayfa / page 2. Üst bilgi ve alt bilgi burada da görünmeli / the header and footer should show here too.')),
        options: () => {
            const picture = framedSquarePng(32);
            return {
                sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:footerReference w:type="default" r:id="rIdFooter1"/>',
                parts: [
                    { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1',
                        inner: p(r('ÜST BİLGİ — Örnek Mahkemesi ') + pictureRun('rIdPicture', 24, 24)),
                        rels: { rIdPicture: 'media/square.png' } },
                    { name: 'footer1.xml', root: 'ftr', type: 'footer', id: 'rIdFooter1',
                        inner: p(r('ALT BİLGİ — 2026/0000 ') + pictureRun('rIdPicture', 24, 24)),
                        rels: { rIdPicture: 'media/square.png' } }
                ],
                files: { 'word/media/square.png': picture }
            };
        }
    },
    {
        id: 'page-background',
        title: {
            tr: 'Üst bilgideki, metnin arkasında duran büyük resim her sayfanın arka planı olarak gösteriliyor mu?',
            en: 'Is a large picture behind the text, in the header, shown as the background of every page?'
        },
        lookFor: {
            tr: 'Belge iki sayfadır. Mavi çerçeveli bir kare hem 1. hem 2. sayfada, metnin arkasında görünmeli: sol ve sağ kenardan ' +
                'yaklaşık 3,5 cm, üstten yaklaşık 10,6 cm içeride, yaklaşık 14 cm eninde ve boyunda. Öyleyse doğru okunuyor. Kare başka ' +
                'yerde ya da başka boyuttaysa, bozuksa (kare değilse), yineleniyorsa, yalnızca 1. sayfadaysa, metni örtüyorsa ya da hiç ' +
                'görünmüyorsa ne gördüğünüzü yazın; başka bir şey görünüyorsa sonuç belirsizdir.',
            en: 'The document has two pages. A square with a blue frame should show behind the text on both page 1 and page 2: about ' +
                '3.5 cm in from the left and right edges, about 10.6 cm down from the top, and about 14 cm wide and high. Then it is read ' +
                'right. Elsewhere or at another size, distorted (not a square), repeated, only on page 1, over the text or not shown at ' +
                'all: note what you see. Anything else: inconclusive.'
        },
        body: () => p(r('1. sayfa / page 1. Sonraki sayfaya geçmek için sayfa sonu / page break follows.')) +
            p(PAGE_BREAK) +
            p(r('2. sayfa / page 2. Kare burada da görünmeli / the square should show here too.')),
        options: () => ({
            sectPr: '<w:headerReference w:type="default" r:id="rIdHeader1"/>',
            parts: [{ name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1',
                inner: p(pictureBehindText('rIdPicture', { left: 100, top: 300, width: 395, height: 395 })),
                rels: { rIdPicture: 'media/square.png' } }],
            files: { 'word/media/square.png': framedSquarePng(64) }
        })
    },
    {
        id: 'list-numbering',
        title: {
            tr: 'Editör bir listenin (ListId) numaralarını nasıl sayıyor: numarasız bir paragraftan sonra, yeni bir üst maddenin altında ve ayrı bir ListId\'de?',
            en: 'How does the editor count a list\'s (ListId) numbers: after an unnumbered paragraph, under a new parent item, and in a separate ListId?'
        },
        lookFor: {
            tr: 'Her maddenin metni Word\'ün orada gösterdiği numarayı söyler. Numaralar sırayla 1., a), b), 2., a), numarasız ' +
                'paragraf, 3., sonra ayrı listede 1. olmalı. Öyleyse editör bir ListId\'yi Word gibi sayıyor. "üç" 1. gösteriyorsa ' +
                'liste numarasız paragraftan sonra yeniden başlıyor. İkinci "a" c) gösteriyorsa alt düzey yeni üst maddenin altında ' +
                'yeniden başlamıyor. Ayrı liste 4. (ya da 1. dışında bir numara) gösteriyorsa editör ListId başına saymıyor. Birden ' +
                'çok fark varsa hepsini yazın; başka bir şey görünüyorsa sonuç belirsizdir.',
            en: 'Each item\'s text says the number Word shows there. The numbers should run 1., a), b), 2., a), the unnumbered ' +
                'paragraph, 3., then 1. in the separate list. Then the editor counts a ListId as Word does. "üç" showing 1.: the ' +
                'list restarts after an unnumbered paragraph. The second "a" showing c): the sub-level doesn\'t restart under a new ' +
                'parent item. The separate list showing 4. (or any number other than 1.): the editor doesn\'t count per ListId. ' +
                'More than one difference: note each. Anything else: inconclusive.'
        },
        body: () => p(r('bir — Word: 1.'), numPr(1)) +
            p(r('a — Word: a)'), numPr(1, 1)) +
            p(r('b — Word: b)'), numPr(1, 1)) +
            p(r('iki — Word: 2.'), numPr(1)) +
            p(r('a — Word: a) (yeni üst madde altında yeniden / restarted under a new parent)'), numPr(1, 1)) +
            p(r('Numarasız paragraf; liste sürüyor / unnumbered paragraph; the list goes on')) +
            p(r('üç — Word: 3. (aynı listenin ikinci w:num\'u / the same list\'s second w:num)'), numPr(2)) +
            p(r('Ayrı liste / separate list:')) +
            p(r('ayrı liste — Word: 1.'), numPr(3)),
        options: () => ({ numbering: SHARED_NUMBERING })
    },
    {
        id: 'list-level-indent',
        title: {
            tr: 'Editör liste paragraflarını ListLevel\'e göre kendiliğinden girintiliyor mu?',
            en: 'Does the editor indent list paragraphs by their ListLevel on its own?'
        },
        lookFor: {
            tr: 'Başvuru satırları 36 pt ve 72 pt konumunu gösterir. Word\'de üç maddenin metni sırayla 36, 72 ve 0 pt\'de ' +
                'başlar; dönüştürücü düzeyin girintisini LeftIndent olarak yazar (36 ve 72), üçüncünün kendi girintisi 0\'dır. ' +
                'İlk iki madde 36 ve 72 pt işaretlerinin altında başlıyorsa editör LeftIndent\'i kullanıyor, eşleme doğrudur. ' +
                'Daha sağda başlıyorlarsa editör kendi düzey girintisini LeftIndent\'e ekliyor; üçüncünün başladığı yer bu ek ' +
                'girintiyi gösterir. Başka bir şey görünüyorsa sonuç belirsizdir.',
            en: 'The reference lines mark 36 pt and 72 pt. In Word, the three items\' text starts at 36, 72 and 0 pt; the ' +
                'converter writes the level\'s indent as LeftIndent (36 and 72), and the third has an indent of 0 of its own. The ' +
                'first two under the 36 and 72 pt marks: the editor uses LeftIndent, the mapping is right. Further right: the ' +
                'editor adds its own level indent to LeftIndent, and where the third starts shows how much. Anything else: ' +
                'inconclusive.'
        },
        body: () => p(r('| ← 36 pt (başvuru / reference)'), indent(36)) +
            p(r('| ← 72 pt (başvuru / reference)'), indent(72)) +
            p(r('düzey 0, kendi girintisi yok / level 0, no indent of its own — Word: 36 pt'), numPr(1)) +
            p(r('düzey 1, kendi girintisi yok / level 1, no indent of its own — Word: 72 pt'), numPr(1, 1)) +
            p(r('düzey 0, paragraf girintisi 0 / level 0, paragraph indent 0 — Word: 0 pt'), numPr(1) + indent(0, ' w:hanging="0"')),
        options: () => ({ numbering: LEVEL_INDENT_NUMBERING })
    },
    {
        id: 'tabs-justified',
        title: {
            tr: 'Sekme durakları (TabSet) iki yana yaslı bir paragrafta (Alignment="3") da uygulanıyor mu?',
            en: 'Are tab stops (TabSet) applied in a justified paragraph (Alignment="3") too?'
        },
        lookFor: {
            tr: 'Başvuru satırı 96 pt konumunu gösterir. Altındaki üç "etiket" satırının ilki sola yaslı, ikincisi ve ' +
                'üçüncüsü iki yana yaslıdır; üçünün de 96 pt\'de bir sekme durağı vardır. Üç | de 96 pt işaretinin altındaysa ' +
                'editör iki yana yaslı paragrafta da TabSet\'i uyguluyor. Sola yaslı satırdaki | işaretin altında, iki yana ' +
                'yaslı satırlardakiler "etiket"ten kısa bir boşluk sonra duruyorsa TabSet iki yana yaslı paragrafta yok ' +
                'sayılıyor. Hiçbiri işaretin altında değilse bu, tabset-origin örneğinin sorusudur. Son paragrafın öteki ' +
                'satırlarının iki yana yaslanıp yaslanmadığını da yazın. Başka bir şey görünüyorsa sonuç belirsizdir.',
            en: 'The reference line marks 96 pt. Of the three "etiket" lines below it, the first is left-aligned, the second ' +
                'and third justified; all three have a tab stop at 96 pt. All three | under the 96 pt mark: the editor applies ' +
                'TabSet in justified paragraphs too. The | of the left-aligned line under the mark, and those of the justified ' +
                'lines a short gap after "etiket": TabSet is ignored in a justified paragraph. None under the mark: that is ' +
                'the tabset-origin sample\'s question. Also note whether the last paragraph\'s other lines are justified. ' +
                'Anything else: inconclusive.'
        },
        body: () => p(r('| ← 96 pt (başvuru / reference)'), indent(96)) +
            p(r('etiket') + TAB + r('|'), leftTab(96)) +
            p(r('etiket') + TAB + r('|'), leftTab(96) + JUSTIFIED) +
            p(r('etiket') + TAB + r('| İki yana yaslı, birden çok satırlı paragraf / justified paragraph of several lines: ' +
                'Örnek Mahallesi Örnek Sokak No: 0, Örnek İlçe / Örnek İl; bu paragraf sayfa genişliğini aşacak kadar uzundur, ' +
                'alt satırlara kaymalı ve son satırı dışında her satırı iki kenara yaslanmalıdır.'), leftTab(96) + JUSTIFIED)
    },
    {
        id: 'page-number',
        title: {
            tr: 'Editör, Docs.md\'deki örnek pageNumber-* alt bilgi özniteliklerinden bir sayfa numarası çiziyor mu? (kit tarafından değiştirilmiş)',
            en: 'Does the editor draw a page number from Docs.md\'s example pageNumber-* footer attributes? (edited by the kit)'
        },
        lookFor: {
            tr: 'Belge iki sayfadır. Bu dosya, dönüştürücünün çıktısına, alt bilgi öğesine (<footer>) Docs.md\'deki örnek ' +
                'pageNumber-* öznitelikleri eklenerek elde edildi; dönüştürücü alt bilgideki PAGE alanını yazmaz. Alt bilgide ' +
                '("ALT BİLGİ") 1. sayfada 1, 2. sayfada 2 numarası görünmeli. Görünüyorsa nerede olduğunu (sol, orta, sağ; alt ' +
                'bilgi yazısından önce mi sonra mı) ve biçimini (1, - 1 -, Sayfa 1, 1/2 gibi) yazın. Numara yoksa öznitelikler bu ' +
                'değerlerle numara çizmiyor. Editör dosyayı açmıyor ya da hata veriyorsa bunu yazın. Başka bir şey görünüyorsa ' +
                'sonuç belirsizdir.',
            en: 'The document has two pages. This file is the converter\'s output with Docs.md\'s example pageNumber-* ' +
                'attributes added to the footer element (<footer>); the converter doesn\'t write the footer\'s PAGE field. The ' +
                'footer ("ALT BİLGİ") should show the number 1 on page 1 and 2 on page 2. If a number shows, note where (left, ' +
                'centre, right; before or after the footer text) and its form (1, - 1 -, Sayfa 1, 1/2...). No number: the ' +
                'attributes draw none with these values. The editor won\'t open the file or reports an error: note that. ' +
                'Anything else: inconclusive.'
        },
        body: () => p(r('1. sayfa / page 1. Sonraki sayfaya geçmek için sayfa sonu / page break follows.')) +
            p(PAGE_BREAK) +
            p(r('2. sayfa / page 2. Alt bilgide burada 2 numarası görünmeli / the footer should show the number 2 here.')),
        options: () => ({
            sectPr: '<w:footerReference w:type="default" r:id="rIdFooter1"/>',
            parts: [
                { name: 'footer1.xml', root: 'ftr', type: 'footer', id: 'rIdFooter1',
                    inner: p(r('ALT BİLGİ — sayfa numarası / page number: ') + PAGE_FIELD) }
            ]
        }),
        derive: withDocumentedPageNumber
    }
];

/**
 * The intro every sample starts with: a heading naming it, then what to look for, in Turkish and then English
 */
const intro = ({ id, lookFor }) => p(r(`Örnek ${id}`, BOLD + '<w:sz w:val="28"/>')) + p(r(lookFor.tr)) + p(r(lookFor.en));

/**
 * The content.xml with a line break ("\n") in the text pool between every two top-level body
 * paragraphs, and every later offset shifted to match. The formatting runs are otherwise the same.
 * Only for a document whose <elements> holds nothing but paragraphs, laid out one after another.
 * This is the kit's own edit, to compare with what the generator writes; the generator never does it.
 * @param {string} xml - A content.xml the generator wrote
 * @returns {string}
 */
function withBodyNewlines(xml) {
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    const children = [...doc.querySelector('elements').children];
    if (children.some(el => el.localName !== 'paragraph')) throw new Error('withBodyNewlines: only body paragraphs are supported');
    const ranges = children.map(paragraph => {
        const pieces = [...paragraph.querySelectorAll('[startOffset]')].map(el =>
            [Number(el.getAttribute('startOffset')), Number(el.getAttribute('startOffset')) + Number(el.getAttribute('length'))]);
        return [Math.min(...pieces.map(([start]) => start)), Math.max(...pieces.map(([, end]) => end))];
    });
    for (let i = 1; i < ranges.length; i++) {
        if (ranges[i][0] !== ranges[i - 1][1]) throw new Error('withBodyNewlines: paragraphs must follow one another');
    }
    // A line break at the end of each paragraph but the last
    const breaks = ranges.slice(0, -1).map(([, end]) => end);
    const shift = offset => breaks.filter(at => at <= offset).length;

    const pool = /<content><!\[CDATA\[([\s\S]*?)\]\]><\/content>/;
    const text = xml.match(pool)[1];
    let edited = text;
    for (const at of [...breaks].reverse()) edited = edited.slice(0, at) + '\n' + edited.slice(at);
    const poolEnd = xml.search(pool) + xml.match(pool)[0].length;
    return xml.slice(0, poolEnd).replace(pool, () => `<content><![CDATA[${edited}]]></content>`) +
        xml.slice(poolEnd).replace(/startOffset="(\d+)"/g, (_, offset) => `startOffset="${Number(offset) + shift(Number(offset))}"`);
}

/**
 * The content.xml with Docs.md's example page-number attributes (DOCUMENTED_PAGE_NUMBER) on its
 * <footer>, which the generator writes with no attributes. Nothing else changes. This is the kit's
 * own edit, to ask whether the editor draws a page number from them; the generator never does it.
 * @param {string} xml - A content.xml the generator wrote, with one <footer>
 * @returns {string}
 */
function withDocumentedPageNumber(xml) {
    // Only the markup after the text pool, whose text may itself say "<footer>"
    const pool = xml.match(/<content><!\[CDATA\[[\s\S]*?\]\]><\/content>/);
    const poolEnd = pool ? pool.index + pool[0].length : 0;
    const markup = xml.slice(poolEnd);
    const footers = markup.split('<footer>').length - 1;
    if (footers !== 1) throw new Error(`withDocumentedPageNumber: expected one <footer>, found ${footers}`);
    const attributes = DOCUMENTED_PAGE_NUMBER.map(([name, value]) => ` ${name}="${value}"`).join('');
    return xml.slice(0, poolEnd) + markup.replace('<footer>', () => `<footer${attributes}>`);
}

/**
 * A .udf holding this content.xml, zipped as the generator zips it
 * @param {string} xml
 * @returns {Promise<Buffer>}
 */
function zipUdf(xml) {
    const zip = new JSZip();
    zip.file('content.xml', xml);
    return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

/**
 * Build every sample in memory, through the real parser and generator
 * @returns {Promise<Array<{id: string, title: {tr: string, en: string}, lookFor: {tr: string, en: string},
 *   docx: Buffer, udf: Buffer, xml: string}>>}
 */
async function buildEditorKit() {
    const kit = [];
    for (const sample of SAMPLES) {
        const docx = await buildDocx(intro(sample) + sample.body(), sample.options ? sample.options() : {});
        const converted = await convert(docx);
        let { xml, udf } = converted;
        if (sample.derive) {
            xml = sample.derive(xml);
            udf = await zipUdf(xml);
        }
        kit.push({ id: sample.id, title: sample.title, lookFor: sample.lookFor, docx, udf, xml });
    }
    return kit;
}

/**
 * The converter revision: the repository's short commit, or "unknown" outside a git checkout
 * @returns {string}
 */
function converterRevision() {
    try {
        return execFileSync('git', ['rev-parse', '--short', 'HEAD'], { cwd: ROOT, stdio: ['ignore', 'pipe', 'ignore'] })
            .toString().trim() || 'unknown';
    } catch {
        return 'unknown';
    }
}

/**
 * The kit's index, OKU-BENI.txt: how to use it, the converter revision, where the observation
 * sheet is, and each sample's id, question and what to look for, in Turkish and then English
 * @param {Array<{id: string, title: {tr: string, en: string}, lookFor: {tr: string, en: string}}>} kit
 * @param {string} revision
 * @returns {string}
 */
function kitIndex(kit, revision) {
    const lines = [
        'UYAP Doküman Editörü doğrulama kiti / UYAP Document Editor validation kit',
        '',
        `Dönüştürücü sürümü / Converter revision: ${revision}`,
        '',
        'Her örnek için iki dosya vardır: <id>.docx (kaynak) ve <id>.udf (dönüştürücünün çıktısı). .udf dosyasını resmi',
        'UYAP Doküman Editörü\'nde açın; belgenin ilk satırları neye bakılacağını söyler. body-newline-b.udf (body-newline-a',
        'ile karşılaştırmak için) ve page-number.udf (alt bilgisine belgelenmiş sayfa numarası öznitelikleri eklenmiş), dönüştürücü',
        'çıktısı kit tarafından değiştirilerek yapılmıştır. Her dosya uydurma örnek içerik taşır.',
        '',
        'Each sample has two files: <id>.docx (the source) and <id>.udf (the converter\'s output). Open the .udf in the',
        'official UYAP Document Editor; the document\'s first lines say what to look for. body-newline-b.udf (to compare',
        'with body-newline-a) and page-number.udf (with the documented page-number attributes added to its footer) are the',
        'converter\'s output edited by the kit. Every file holds invented placeholder content.',
        '',
        `Her sonucun dönüştürücüde neyi değiştirdiği ve gözlemin nasıl kaydedileceği: ${SHEET}`,
        `What each outcome changes in the converter, and how to record an observation: ${SHEET}`,
        ''
    ];
    for (const { id, title, lookFor } of kit) {
        lines.push(`== ${id} ==`, `Soru: ${title.tr}`, `Question: ${title.en}`, `Bakılacak: ${lookFor.tr}`, `Look for: ${lookFor.en}`, '');
    }
    return lines.join('\n');
}

/**
 * Write the kit to editor-kit/, replacing the files a previous run wrote
 * @param {string} [dir]
 * @returns {Promise<Array<string>>} The files written, relative to dir
 */
async function writeEditorKit(dir = OUTPUT_DIR) {
    fs.mkdirSync(dir, { recursive: true });
    for (const name of fs.readdirSync(dir)) {
        if (/\.(docx|udf)$/.test(name) || name === INDEX_FILE) fs.rmSync(path.join(dir, name));
    }
    const kit = await buildEditorKit();
    const written = [];
    for (const { id, docx, udf } of kit) {
        fs.writeFileSync(path.join(dir, `${id}.docx`), docx);
        fs.writeFileSync(path.join(dir, `${id}.udf`), udf);
        written.push(`${id}.docx`, `${id}.udf`);
    }
    fs.writeFileSync(path.join(dir, INDEX_FILE), kitIndex(kit, converterRevision()));
    written.push(INDEX_FILE);
    return written;
}

if (require.main === module) {
    writeEditorKit().then(written => {
        console.log(`${written.length} files written to ${path.relative(process.cwd(), OUTPUT_DIR) || '.'}/:`);
        for (const name of written) console.log(`  ${name}`);
    }).catch(error => {
        console.error(error);
        process.exitCode = 1;
    });
}

module.exports = { buildEditorKit, withBodyNewlines, withDocumentedPageNumber, DOCUMENTED_PAGE_NUMBER, kitIndex, converterRevision, writeEditorKit, framedSquarePng, SHEET };
