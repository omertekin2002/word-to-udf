/**
 * Every way Word has to hide a word, in every place Word has for one: small documents for tests/hidden-matrix.test.js.
 * A way gives what it sets on the run, its paragraph, its table cell or its text box, and says whether the word can be
 * read in Word. A place puts the word there, between two words anyone can read.
 */

const { buildDocx } = require('./index');

const SECRET = 'Perihan';
const NEAR = 'Meydan';
const FAR = 'Kapanış';

const EMU = 12700;
const PICTURE = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR42mNgYGAAAAAEAAHI6uv5AAAAAElFTkSuQmCC', 'base64');
const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
const tag = (name, inner) => (inner ? `<w:${name}>${inner}</w:${name}>` : '');
const p = (inner, pPr = '') => `<w:p>${tag('pPr', pPr)}${inner}</w:p>`;
const r = (text, rPr = '') => `<w:r>${tag('rPr', rPr)}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const color = value => `<w:color w:val="${value}"/>`;
const shd = (fill, val = 'clear', ink = 'auto') => `<w:shd w:val="${val}" w:color="${ink}" w:fill="${fill}"/>`;
const srgb = (value, more = '') => `<a:solidFill><a:srgbClr val="${value}">${more}</a:srgbClr></a:solidFill>`;
const size = halfPoints => `<w:sz w:val="${halfPoints}"/><w:szCs w:val="${halfPoints}"/>`;

const cell = (inner, tcPr = '') => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${tcPr}</w:tcPr>${inner}</w:tc>`;
const table = (rows, tblPr = '') => `<w:tbl><w:tblPr>${tblPr}<w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows}</w:tbl>`;
const row = (cells, trPr = '') => `<w:tr>${tag('trPr', trPr)}${cells}</w:tr>`;

const inline = (graphic, width = 300, height = 60) => `<w:r><w:drawing><wp:inline><wp:extent cx="${width * EMU}" cy="${height * EMU}"/><wp:docPr id="7" name="Nesne"/><a:graphic>${graphic}</a:graphic></wp:inline></w:drawing></w:r>`;
const floating = (graphic, { x = 0, y = 0, width = 300, height = 60, from = ['column', 'paragraph'], behind = 0, wrap = '<wp:wrapNone/>', docPr = '' } = {}) =>
    `<w:r><w:drawing><wp:anchor simplePos="0" relativeHeight="5" behindDoc="${behind}" locked="0" layoutInCell="1" allowOverlap="1">` +
    `<wp:positionH relativeFrom="${from[0]}"><wp:posOffset>${Math.round(x * EMU)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="${from[1]}"><wp:posOffset>${Math.round(y * EMU)}</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${width * EMU}" cy="${height * EMU}"/>${wrap}<wp:docPr id="8" name="Nesne" ${docPr}/><a:graphic>${graphic}</a:graphic></wp:anchor></w:drawing></w:r>`;
const shape = (fill, text = '', { x = 0, y = 0, width = 300, height = 60, body = '' } = {}) => `<wps:wsp><wps:cNvPr id="9" name="Kutu"/><wps:cNvSpPr/><wps:spPr>` +
    `<a:xfrm><a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${width * EMU}" cy="${height * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}</wps:spPr>` +
    `${text ? `<wps:txbx><w:txbxContent>${text}</w:txbxContent></wps:txbx>` : ''}<wps:bodyPr ${body}/></wps:wsp>`;
const single = inner => `<a:graphicData uri="${WPS}">${inner}</a:graphicData>`;
const group = (inner, width = 300, height = 60) => `<a:graphicData uri="${WPG}"><wpg:wgp xmlns:wpg="${WPG}"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/>` +
    `<a:ext cx="${width * EMU}" cy="${height * EMU}"/><a:chOff x="0" y="0"/><a:chExt cx="${width * EMU}" cy="${height * EMU}"/></a:xfrm></wpg:grpSpPr>${inner}</wpg:wgp></a:graphicData>`;
const NO_FILL = '<a:noFill/>';

const THEME = '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="x"><a:themeElements><a:clrScheme name="x"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>' +
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>' +
    ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'].map((value, i) => `<a:accent${i + 1}><a:srgbClr val="${value}"/></a:accent${i + 1}>`).join('') +
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme></a:themeElements></a:theme>';

// Each way: { sees, run, paragraph, cell, table, styles, box, ... }; sees: whether the word can be read in Word
const style = (type, id, inner, more = '') => `<w:style w:type="${type}" w:styleId="${id}" ${more}><w:name w:val="${id}"/>${inner}</w:style>`;
const RUN_WAYS = {
    // The color of what is behind it
    whiteOnPage: { run: color('FFFFFF'), on: 'page' },
    nearlyWhiteOnPage: { run: color('FDFDFD'), on: 'page' },
    paleYellowOnPage: { run: color('FFFFF0'), on: 'page' },
    themeWhite: { run: '<w:color w:val="auto" w:themeColor="background1"/>', on: 'page' },
    whiteByStyle: { run: '<w:rStyle w:val="Beyaz"/>', styles: style('character', 'Beyaz', tag('rPr', color('FFFFFF'))), on: 'page' },
    runShading: { run: color('1F3864') + shd('1F3864') },
    runShadingSolid: { run: color('1F3864') + shd('auto', 'solid', '1F3864') },
    runShadingSolidAuto: { run: color('000000') + shd('auto', 'solid', 'auto') },
    runShadingSolidAutoOnFill: { run: color('000000') + shd('FFFF00', 'solid', 'auto') },
    runShadingPattern: { run: color('000000') + shd('auto', 'pct95', '000000') },
    runShadingPatternAuto: { run: color('0D0D0D') + shd('FFFFFF', 'pct95', 'auto') },
    runShadingTheme: { run: color('4472C4') + '<w:shd w:val="clear" w:color="auto" w:fill="auto" w:themeFill="accent1"/>' },
    runShadingWhite: { run: color('FFFFFF') + shd('FFFFFF') },
    highlightBlack: { run: `${color('000000')}<w:highlight w:val="black"/>` },
    highlightYellow: { run: `${color('FFFF00')}<w:highlight w:val="yellow"/>` },
    highlightWhite: { run: `${color('FFFFFF')}<w:highlight w:val="white"/>` },
    highlightOverShading: { run: `${color('FF0000')}<w:highlight w:val="red"/>${shd('FFFFFF')}` },
    highlightByStyle: { run: '<w:rStyle w:val="Bant"/>', styles: style('character', 'Bant', tag('rPr', color('000000') + shd('000000'))) },
    // Fills and effects
    transparentFill: { run: `<w14:textFill ${W14}><w14:noFill/></w14:textFill>` },
    alphaFill: { run: `<w14:textFill ${W14}><w14:solidFill><w14:srgbClr w14:val="000000"><w14:alpha w14:val="100000"/></w14:srgbClr></w14:solidFill></w14:textFill>` },
    whiteTextFill: { run: `${color('000000')}<w14:textFill ${W14}><w14:solidFill><w14:srgbClr w14:val="FFFFFF"/></w14:solidFill></w14:textFill>`, on: 'page' },
    whiteGradientFill: { run: `${color('000000')}<w14:textFill ${W14}><w14:gradFill><w14:gsLst><w14:gs w14:pos="0"><w14:srgbClr w14:val="FFFFFF"/></w14:gs><w14:gs w14:pos="100000"><w14:srgbClr w14:val="FEFEFE"/></w14:gs></w14:gsLst><w14:lin w14:ang="0" w14:scaled="0"/></w14:gradFill></w14:textFill>`, on: 'page' },
    transparentGradientFill: { run: `${color('000000')}<w14:textFill ${W14}><w14:gradFill><w14:gsLst>${[0, 100000].map(at => `<w14:gs w14:pos="${at}"><w14:srgbClr w14:val="000000"><w14:alpha w14:val="100000"/></w14:srgbClr></w14:gs>`).join('')}</w14:gsLst><w14:lin w14:ang="0" w14:scaled="0"/></w14:gradFill></w14:textFill>` },
    // Too small to be seen
    halfPoint: { run: size(1) },
    onePoint: { run: size(2) },
    onePointByStyle: { run: '<w:rStyle w:val="Ufak"/>', styles: style('character', 'Ufak', tag('rPr', size(2))) },
    onePercentWide: { run: '<w:w w:val="1"/>' },
    fitToNothing: { run: '<w:fitText w:val="10" w:id="5"/>' },
    letterPile: { run: '<w:spacing w:val="-400"/>' },
    // Hidden text
    vanish: { run: '<w:vanish/>' },
    vanishByStyle: { run: '<w:rStyle w:val="Gizli"/>', styles: style('character', 'Gizli', tag('rPr', '<w:vanish/>')) },
    vanishByBase: { run: '<w:rStyle w:val="Alt"/>', styles: style('character', 'Gizli', tag('rPr', '<w:vanish/>')) + style('character', 'Alt', '<w:basedOn w:val="Gizli"/>') },
    vanishOn: { run: '<w:vanish w:val="on"/>' },
    specVanish: { run: '<w:vanish/><w:specVanish/>' },
    // And the reverse, which can be read
    plain: { sees: true },
    vanishOff: { sees: true, run: '<w:vanish w:val="0"/>' },
    webHidden: { sees: true, run: '<w:webHidden/>' },
    autoOnBlack: { sees: true, run: color('auto') + shd('000000') },
    autoOnSolidAuto: { sees: true, run: shd('auto', 'solid', 'auto') },
    noColorOnHighlight: { sees: true, run: '<w:highlight w:val="black"/>' },
    whiteOnBlack: { sees: true, run: color('FFFFFF') + shd('000000') },
    whiteOnSolidAuto: { sees: true, run: color('FFFFFF') + shd('auto', 'solid', 'auto') },
    whiteOnHighlight: { sees: true, run: `${color('FFFFFF')}<w:highlight w:val="darkBlue"/>` },
    blackOnYellow: { sees: true, run: `${color('000000')}<w:highlight w:val="yellow"/>` },
    grey: { sees: true, run: color('808080') },
    outlined: { sees: true, run: `${color('FFFFFF')}<w14:textOutline ${W14} w14:w="9525"><w14:solidFill><w14:srgbClr w14:val="000000"/></w14:solidFill></w14:textOutline>` },
    outlineEffect: { sees: true, run: '<w:outline/>' },
    twoPoints: { sees: true, run: size(4) },
    fivePoints: { sees: true, run: size(10) },
    condensed: { sees: true, run: '<w:w w:val="50"/><w:spacing w:val="-10"/>' }
};

// Ways that set the paragraph, for the places whose paragraph can be told apart. run: on the word's own run
const PARAGRAPH_WAYS = {
    paragraphShading: { run: color('1F3864'), paragraph: shd('1F3864') },
    paragraphShadingSolid: { run: color('C00000'), paragraph: shd('auto', 'solid', 'C00000') },
    paragraphShadingSolidAuto: { run: color('000000'), paragraph: shd('auto', 'solid', 'auto') },
    paragraphShadingPattern: { run: color('000000'), paragraph: shd('auto', 'pct95', 'auto') },
    paragraphStyleShading: { run: color('1F3864'), paragraph: '<w:pStyle w:val="Zemin"/>', styles: style('paragraph', 'Zemin', tag('pPr', shd('1F3864'))) },
    paragraphStyleColor: { paragraph: '<w:pStyle w:val="Zemin"/>', styles: style('paragraph', 'Zemin', tag('pPr', shd('1F3864')) + tag('rPr', color('1F3864'))), whole: true },
    paragraphStyleWhite: { paragraph: '<w:pStyle w:val="Ak"/>', styles: style('paragraph', 'Ak', tag('rPr', color('FFFFFF'))), whole: true, on: 'page' },
    paragraphStyleVanish: { paragraph: '<w:pStyle w:val="Giz"/>', styles: style('paragraph', 'Giz', tag('rPr', '<w:vanish/>')), whole: true },
    exactLine: { paragraph: '<w:spacing w:line="20" w:lineRule="exact"/>', whole: true, clips: true },
    offPageLeft: { paragraph: '<w:ind w:left="-20000" w:right="20000"/>', whole: true, clips: true },
    offPageRight: { paragraph: '<w:ind w:left="20000" w:right="-20000"/>', whole: true, clips: true },
    frameOffPage: { paragraph: '<w:framePr w:w="3000" w:h="300" w:hRule="exact" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="14000" w:y="20000"/>', clips: true, whole: true, clips: true, body: true },
    whiteOnShading: { sees: true, run: color('FFFFFF'), paragraph: shd('1F3864') },
    whiteOnSolidShading: { sees: true, run: color('FFFFFF'), paragraph: shd('auto', 'solid', 'auto') },
    autoOnShading: { sees: true, paragraph: shd('000000') },
    exactLineRead: { sees: true, paragraph: '<w:spacing w:line="280" w:lineRule="exact"/>' }
};

const CELL_WAYS = {
    cellShading: { run: color('1F3864'), cell: shd('1F3864') },
    cellShadingSolid: { run: color('C00000'), cell: shd('auto', 'solid', 'C00000') },
    cellShadingSolidAuto: { run: color('000000'), cell: shd('auto', 'solid', 'auto') },
    cellShadingPattern: { run: color('000000'), cell: shd('auto', 'pct95', 'auto') },
    cellShadingTheme: { run: color('ED7D31'), cell: '<w:shd w:val="clear" w:color="auto" w:fill="auto" w:themeFill="accent2"/>' },
    tableStyleShading: { run: color('1F3864'), table: '<w:tblStyle w:val="Koyu"/>', styles: style('table', 'Koyu', tag('tcPr', shd('1F3864'))) },
    tableStyleColor: { table: '<w:tblStyle w:val="Koyu"/>', styles: style('table', 'Koyu', tag('rPr', color('1F3864')) + tag('tcPr', shd('1F3864'))), whole: true },
    tableStyleSolidAuto: { run: color('000000'), table: '<w:tblStyle w:val="Koyu"/>', styles: style('table', 'Koyu', tag('tcPr', shd('auto', 'solid', 'auto'))) },
    tableStyleWhite: { table: '<w:tblStyle w:val="Koyu"/>', styles: style('table', 'Koyu', tag('rPr', color('FFFFFF'))), whole: true },
    tableStyleVanish: { table: '<w:tblStyle w:val="Koyu"/>', styles: style('table', 'Koyu', tag('rPr', '<w:vanish/>')), whole: true },
    tableStyleParagraphShading: { run: color('1F3864'), table: '<w:tblStyle w:val="Koyu"/>', styles: style('table', 'Koyu', tag('pPr', shd('1F3864'))) },
    firstRowShading: { run: color('1F3864'), table: '<w:tblStyle w:val="Koyu"/><w:tblLook w:val="0020" w:firstRow="1"/>', styles: style('table', 'Koyu', `<w:tblStylePr w:type="firstRow">${tag('tcPr', shd('1F3864'))}</w:tblStylePr>`) },
    firstRowWhite: { table: '<w:tblStyle w:val="Koyu"/><w:tblLook w:val="0020" w:firstRow="1"/>', styles: style('table', 'Koyu', `<w:tblStylePr w:type="firstRow">${tag('rPr', color('FFFFFF'))}</w:tblStylePr>`), whole: true },
    exactRow: { row: '<w:trHeight w:val="20" w:hRule="exact"/>', whole: true, clips: true },
    // Word draws the table's own shading only between its cells
    tableShading: { sees: true, run: color('1F3864'), table: shd('1F3864') },
    whiteInDarkCell: { sees: true, run: color('FFFFFF'), cell: shd('1F3864') },
    autoInDarkCell: { sees: true, cell: shd('auto', 'solid', 'auto') },
    whiteInStyledCell: { sees: true, run: color('FFFFFF'), table: '<w:tblStyle w:val="Koyu"/>', styles: style('table', 'Koyu', tag('tcPr', shd('1F3864'))) }
};

const gradient = (...colors) => `<a:gradFill><a:gsLst>${colors.map((value, i) => `<a:gs pos="${Math.round(i * 100000 / (colors.length - 1))}"><a:srgbClr val="${value}"/></a:gs>`).join('')}</a:gsLst></a:gradFill>`;
const BOX_WAYS = {
    boxFill: { run: color('1F3864'), fill: srgb('1F3864') },
    boxFillTheme: { run: color('4472C4'), fill: '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>' },
    boxFillPreset: { run: color('000000'), fill: '<a:solidFill><a:prstClr val="black"/></a:solidFill>' },
    boxFillSystem: { run: color('FFFFFF'), fill: '<a:solidFill><a:sysClr val="window" lastClr="FFFFFF"/></a:solidFill>' },
    boxFillPattern: { run: color('1F3864'), fill: '<a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="1F3864"/></a:fgClr><a:bgClr><a:srgbClr val="1F3864"/></a:bgClr></a:pattFill>' },
    boxFillGradient: { run: color('1F3864'), fill: gradient('1F3864', '1F3866') },
    boxNoFill: { run: color('FFFFFF'), fill: NO_FILL },
    boxNoFillAtAll: { run: color('FFFFFF'), fill: '' },
    boxClear: { run: color('FFFFFF'), fill: srgb('000000', '<a:alpha val="0"/>') },
    boxOffPage: { fill: NO_FILL, place: { x: -900, y: 0, from: ['page', 'paragraph'] }, whole: true, clips: true },
    boxAbovePage: { fill: NO_FILL, place: { x: 100, y: -500, from: ['page', 'page'] }, whole: true, clips: true },
    boxTooLow: { fill: NO_FILL, place: { x: 100, y: 1500, from: ['page', 'page'] }, whole: true, clips: true },
    boxHidden: { fill: NO_FILL, place: { docPr: 'hidden="1"' }, whole: true },
    boxTooSmall: { fill: NO_FILL, place: { width: 200, height: 2 }, whole: true, clips: true },
    whiteInDarkBox: { sees: true, run: color('FFFFFF'), fill: srgb('1F3864') },
    blackInWhiteBox: { sees: true, run: color('000000'), fill: srgb('FFFFFF') },
    autoInDarkBox: { sees: true, fill: srgb('000000') }
};

// Taken out by a tracked change: the final text, which is written, is without them. Then something laid over the words
const deleted = (tagName, run) => `<w:${tagName} w:id="5" w:author="Yazar">${tagName === 'del' ? run.replaceAll('w:t>', 'w:delText>').replaceAll('<w:t ', '<w:delText ') : run}</w:${tagName}>`;
const CHANGE_WAYS = {
    deletion: { removed: true, as: run => deleted('del', run) },
    movedAway: { removed: true, as: run => deleted('moveFrom', run) },
    coveredByShape: { whole: true, clips: true, over: floating(single(shape(srgb('FFFFFF'), '', { height: 30 })), { height: 30 }) },
    coveredByPicture: { whole: true, clips: true, over: floating(`<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="4" name="Resim"/><pic:cNvPicPr/></pic:nvPicPr>` +
        `<pic:blipFill><a:blip r:embed="rId_image1"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${300 * EMU}" cy="${30 * EMU}"/></a:xfrm></pic:spPr></pic:pic></a:graphicData>`, { height: 30 }) },
    shapeBehind: { sees: true, whole: true, over: floating(single(shape(srgb('DDEEFF'), '', { height: 30 })), { height: 30, behind: 1 }) }
};

/** The word with a way's formatting between two others anyone can read. whole: the way hides the paragraph's other words too */
const words = (way, wrap = inner => inner) => (way.whole ? '' : r(`${NEAR} `)) + wrap((way.as || (run => run))(r(SECRET, way.run))) + (way.whole ? '' : r(` ${NEAR}`)) + (way.over || '');
const paragraph = (way, wrap) => p(words(way, wrap), way.paragraph);
const tableOf = (way, inner) => table(row(cell(inner, way.cell) + cell(p(r('Komşu')), way.cell), way.row) + row(cell(p(r('Alt'))) + cell(p(r('Satır')))), way.table);
const field = result => ['begin', null, 'separate', result, 'end'].map((part, i) => (i === 1 ? '<w:r><w:instrText xml:space="preserve"> REF Yer </w:instrText></w:r>' : i === 3 ? part : `<w:r><w:fldChar w:fldCharType="${part}"/></w:r>`)).join('');
const part = (kind, inner) => ({
    parts: [{ name: `${kind}1.xml`, root: kind === 'header' ? 'hdr' : 'ftr', type: kind, id: `rId_${kind}`, inner, rels: { rId_image1: 'media/image1.png' } }],
    sectPr: `<w:${kind}Reference w:type="default" r:id="rId_${kind}"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>`
});
const box = (inner, way = {}) => inline(single(shape(way.fill || NO_FILL, inner)));
const vmlBox = (inner, way = {}) => `<w:r><w:pict><v:shape style="width:300pt;height:60pt" ${way.vml || 'filled="f"'} stroked="f"><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
const math = way => `<m:oMath><m:r><m:t>a=</m:t></m:r><m:r>${tag('rPr', way.run)}<m:t>${SECRET}</m:t></m:r><m:r><m:t>+b</m:t></m:r></m:oMath>`;

// Each place gives the body and the other parts of the document
const RUN_PLACES = {
    body: way => ({ body: paragraph(way) }),
    hyperlink: way => ({ body: paragraph(way, inner => `<w:hyperlink w:anchor="Yer">${inner}</w:hyperlink>`) }),
    insertion: way => ({ body: paragraph(way, inner => `<w:ins w:id="3" w:author="Yazar">${inner}</w:ins>`) }),
    contentControl: way => ({ body: paragraph(way, inner => `<w:sdt><w:sdtContent>${inner}</w:sdtContent></w:sdt>`) }),
    field: way => ({ body: paragraph(way, field) }),
    simpleField: way => ({ body: paragraph(way, inner => `<w:fldSimple w:instr=" REF Yer ">${inner}</w:fldSimple>`) }),
    mergeField: way => ({ body: paragraph(way, inner => field(inner).replace(' REF Yer ', ' MERGEFIELD Ad ')) }),
    cell: way => ({ body: tableOf(way, paragraph(way)) }),
    nestedCell: way => ({ body: table(row(cell(tableOf(way, paragraph(way)) + p('')) + cell(p(r('Dış'))))) }),
    header: way => part('header', paragraph(way)),
    footer: way => part('footer', paragraph(way)),
    headerCell: way => part('header', tableOf(way, paragraph(way)) + p('')),
    footnote: way => ({ body: p(`${r('Dipnotlu')}<w:r><w:footnoteReference w:id="2"/></w:r>`), footnotes: { 2: paragraph(way) } }),
    endnote: way => ({ body: p(`${r('Sonnotlu')}<w:r><w:endnoteReference w:id="2"/></w:r>`), endnotes: { 2: paragraph(way) } }),
    footnoteCell: way => ({ body: p(`${r('Dipnotlu')}<w:r><w:footnoteReference w:id="2"/></w:r>`), footnotes: { 2: tableOf(way, paragraph(way)) + p('') } }),
    textBox: way => ({ body: p(r('Kutulu') + box(paragraph(way), way)) }),
    vmlTextBox: way => ({ body: p(r('Kutulu') + vmlBox(paragraph(way), way)) }),
    cellTextBox: way => ({ body: table(row(cell(p(box(paragraph(way), way))) + cell(p(r('Yan'))))) }),
    boxCell: way => ({ body: p(r('Kutulu') + box(tableOf(way, paragraph(way)) + p(''), way)) }),
    headerTextBox: way => part('header', p(r('Üst') + box(paragraph(way), way))),
    footnoteTextBox: way => ({ body: p(`${r('Dipnotlu')}<w:r><w:footnoteReference w:id="2"/></w:r>`), footnotes: { 2: p(r('Not') + box(paragraph(way), way)) } }),
    groupedShape: way => ({ body: p(r('Gruplu') + inline(group(shape(way.fill || NO_FILL, paragraph(way), { width: 150 }) + shape(NO_FILL, p(r('Öbür')), { x: 150, width: 150 })))) }),
    listItem: way => ({ body: p(words(way), `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${way.paragraph || ''}`), ...listOf('') }),
    equation: way => ({ body: p(r(`${NEAR} `) + math(way) + r(` ${NEAR}`), way.paragraph) }),
    cellEquation: way => ({ body: tableOf(way, p(r(`${NEAR} `) + math(way) + r(` ${NEAR}`), way.paragraph)) }),
    noteEquation: way => ({ body: p(`${r('Dipnotlu')}<w:r><w:footnoteReference w:id="2"/></w:r>`), footnotes: { 2: p(r(`${NEAR} `) + math(way) + r(` ${NEAR}`), way.paragraph) } }),
    boxEquation: way => ({ body: p(r('Kutulu') + box(p(r(`${NEAR} `) + math(way) + r(` ${NEAR}`), way.paragraph), way)) }),
    formField: way => ({ body: paragraph(way, inner => `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Alan"/><w:enabled/><w:textInput/></w:ffData></w:fldChar></w:r>${field(inner).replace(/^.*?<\/w:r>/, '').replace(' REF Yer ', ' FORMTEXT ')}`) })
};
const listOf = (rPr, text = '%1.') => ({ numbering: `<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>${tag('rPr', rPr)}</w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>` });
const ITEM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
// The word is the list's marker, which takes the level's formatting; its paragraph's can be read
const marker = way => ({ body: p(r(`${NEAR} madde`), ITEM + (way.paragraph || '')), ...listOf(way.run || '', `${SECRET} %1.`) });
RUN_PLACES.marker = marker;
RUN_PLACES.cellMarker = way => ({ ...marker(way), body: tableOf(way, marker(way).body) });
RUN_PLACES.headerMarker = way => ({ ...part('header', marker(way).body), numbering: marker(way).numbering });
RUN_PLACES.boxMarker = way => ({ ...marker(way), body: p(r('Kutulu') + box(marker(way).body, way)) });
RUN_PLACES.noteMarker = way => ({ ...marker(way), body: p(`${r('Dipnotlu')}<w:r><w:footnoteReference w:id="2"/></w:r>`), footnotes: { 2: marker(way).body } });

const boxAt = way => p(floating(single(shape(way.fill, paragraph(way), way.place)), way.place));
Object.assign(RUN_PLACES, {
    floatingBox: way => ({ body: boxAt(way) }),
    cellFloatingBox: way => ({ body: table(row(cell(boxAt(way)) + cell(p(r('Komşu'))))) }),
    headerFloatingBox: way => part('header', boxAt(way))
});
const CELL_PLACES = ['cell', 'nestedCell', 'headerCell', 'footnoteCell', 'boxCell', 'cellEquation', 'cellMarker'];
const BOX_PLACES = ['textBox', 'cellTextBox', 'boxCell', 'headerTextBox', 'footnoteTextBox', 'groupedShape', 'boxEquation', 'boxMarker'];
// Those whose words stand on a background of their own, whatever the page
const PARAGRAPH_PLACES = Object.keys(RUN_PLACES).filter(name => !['hyperlink', 'insertion', 'contentControl', 'mergeField'].includes(name) && !/loatingBox$/.test(name));

/** The document of a way in a place: the arguments of buildDocx */
function hiddenDocx(place, way) {
    const { body = '', styles = '', ...options } = RUN_PLACES[place](way);
    return [p(r('Başlangıç')) + body + p(r(FAR)), { styles: styles + (way.styles || ''), theme: THEME, ...options, media: { 'image1.png': PICTURE } }];
}

/** Every [name, place, way] of the matrix */
function hiddenCases() {
    const cases = [];
    const add = (ways, places) => {
        for (const [name, way] of Object.entries(ways)) for (const place of places) cases.push([`${name} / ${place}`, place, way]);
    };
    add(RUN_WAYS, Object.keys(RUN_PLACES).filter(name => !/loatingBox$/.test(name)));
    add(PARAGRAPH_WAYS, PARAGRAPH_PLACES);
    add(CELL_WAYS, CELL_PLACES);
    add(CHANGE_WAYS, ['body', 'cell', 'nestedCell', 'header', 'footer', 'footnote', 'endnote', 'footnoteCell', 'textBox', 'cellTextBox', 'boxCell', 'headerTextBox', 'listItem']);
    for (const [name, way] of Object.entries(BOX_WAYS)) {
        for (const place of way.place ? ['floatingBox', 'cellFloatingBox', 'headerFloatingBox'] : BOX_PLACES) cases.push([`${name} / ${place}`, place, way]);
    }
    // Laid over a note's text, a drawing isn't looked at (see README.md)
    return cases.filter(([name]) => !/^covered.*(?:note)/.test(name));
}

module.exports = { SECRET, NEAR, FAR, hiddenDocx, hiddenCases, p, r };
