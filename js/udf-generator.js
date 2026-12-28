/**
 * UDF Generator Module
 * Generates UYAP UDF format from parsed document structure
 */

// <pageFormat> values for anything the document's page setup doesn't give, as written
// before page setup was read from the document
const DEFAULT_PAGE_FORMAT = {
    leftMargin: DEFAULT_SIDE_MARGINS.left,
    rightMargin: DEFAULT_SIDE_MARGINS.right,
    topMargin: '14.17322826385498',
    bottomMargin: '14.17322826385498',
    paperOrientation: '1',
    headerFOffset: '20.0',
    footerFOffset: '20.0'
};

// Word's default tab interval in points (720 twips), when the parser gives none. The parser has its
// own DEFAULT_TAB_INTERVAL; this one is kept here on purpose, so the generator doesn't depend on the
// parser's script being loaded. A4 and the written text width are in js/utils.js (writtenTextWidth).
const FALLBACK_TAB_INTERVAL = 36;

// The smallest distance between the default tab stops written, in points (see withDefaultTabStops)
const MIN_TAB_INTERVAL = 5;

// <cell align> for Word's w:vAlign. Top is the default, so it is left out.
const VERTICAL_ALIGN = new Map([
    ['center', 'vcenter'],
    ['bottom', 'bottom']
]);

// The left and right margins of a table cell together, in points (Word's default, 0.19 cm each),
// which its text can't use
const CELL_SIDE_MARGINS = 10.8;

// How a row's text is measured without the fonts (see estimatedTextHeight): the width of a letter and
// of a bold or capital one, the height of a single line, all as shares of the font size and all on
// the large side, so a row is never taken to have more empty space than it has
const LETTER_WIDTH = 0.55;
const WIDE_LETTER_WIDTH = 0.7;
const LINE_HEIGHT = 1.2;

// The least empty space of a row that is written, in points: about a line. Less than that may be only
// the space the editor itself leaves in a cell.
const MIN_ROW_SPACE = 12;

// <cell borderSpec> edge bits
const BORDER_TOP = 1;
const BORDER_RIGHT = 2;
const BORDER_BOTTOM = 4;
const BORDER_LEFT = 8;
const BORDER_ALL = 15; // top, right, bottom and left

// The TabSet alignment codes of centered, right and decimal stops
const CENTER_TAB = 1;
const RIGHT_TAB = 2;
const DECIMAL_TAB = 3;

// Line that sets the footnote and endnote sections off from the text above them
const NOTE_SEPARATOR = '────────────────────';

// Font size of the note numbers and of note text without formatting, in points
const NOTE_TEXT_SIZE = 10;

/**
 * The smallest font size a parsed cell's text, or an empty paragraph's mark, has
 * @param {Object} cell - Parsed cell
 * @returns {number|null} Points; null when nothing in it has a size
 */
function smallestTextSize(cell) {
    const sizes = cell.paragraphs.flatMap(paragraph => {
        const texts = [...(paragraph.marker || []), ...paragraph.runs].filter(run => run.text && run.fontSize);
        return texts.length > 0 ? texts.map(run => run.fontSize) : [paragraph.markRun && paragraph.markRun.fontSize];
    }).filter(Boolean);
    return sizes.length > 0 ? sizes.reduce((least, size) => Math.min(least, size)) : null;
}

/**
 * Whether a parsed cell shows nothing: paragraphs without text, pictures or a list marker
 * @param {Object} cell - Parsed cell
 * @returns {boolean}
 */
function cellIsBlank(cell) {
    return (cell.blocks || cell.paragraphs).every(block => block.type !== 'table' && !block.numbering &&
        block.runs.every(run => run.type === 'text' && run.text.trim() === ''));
}

/**
 * Where a paragraph's first line starts, in points to a tenth, as its tab stops' positions are
 * @param {Object} paragraph - Its leftIndent and firstLineIndent
 * @returns {number}
 */
function firstLineStart({ leftIndent, firstLineIndent }) {
    return Math.round(((leftIndent || 0) + (firstLineIndent || 0)) * 10) / 10;
}

/**
 * Whether Word lines a paragraph of a table cell up at a decimal tab stop though it holds no tab: it
 * is left-aligned, its first stop is a decimal one, after where its first line starts and inside the
 * cell, and it has text, as a column of amounts lined up at the comma. The UDF needs a tab for it.
 * @param {Object} paragraph - Parsed paragraph of a cell
 * @param {number} width - The cell's width in points
 * @returns {boolean}
 */
function alignsAtDecimalStop(paragraph, width) {
    const [stop] = paragraph.tabStops || [];
    const start = firstLineStart(paragraph);
    return Boolean(stop) && stop.alignment === DECIMAL_TAB && stop.position > start && stop.position < width && (paragraph.alignment || 'left') === 'left' && !paragraph.numbering &&
        !paragraph.runs.some(run => run.type === 'tab') && paragraph.runs.some(run => run.type === 'text' && run.text.trim() !== '');
}

/**
 * Whether a cell's text at a decimal stop stays on its line if the editor lines it up at its first point, as
 * Java Swing does, and not at its comma (see decimalStopsAtEnd)
 * @param {Array<Object>} runs - The paragraph's runs, without a tab
 * @param {Object} stop - The stop it is written with
 * @param {number} right - Where the cell's lines end
 * @returns {boolean}
 */
function fitsAtDecimalStop(runs, stop, right) {
    if (stop.alignment !== DECIMAL_TAB) return true;
    const point = runs.findIndex(run => run.type === 'text' && run.text.includes('.'));
    if (point < 0) return true;
    const rest = [{ ...runs[point], text: runs[point].text.slice(runs[point].text.indexOf('.')) }, ...runs.slice(point + 1)];
    return stop.position + widthOfItems(rest).most <= right;
}

/**
 * About how tall a paragraph is, in points, rather more than less: its text's width is guessed from
 * the number of letters, as there are no fonts to measure it with
 * @param {Object} paragraph - Parsed paragraph
 * @param {number} width - The width its lines have, its indents included
 * @returns {number}
 */
function estimatedTextHeight(paragraph, width) {
    const room = Math.max(CELL_SIDE_MARGINS, width - (paragraph.leftIndent || 0) - (paragraph.rightIndent || 0) -
        (paragraph.numbering && !paragraph.numbering.asText ? 18 : 0));
    let size = 0;
    let pictures = 0;
    let lines = 0;
    let used = 0;
    const endLine = () => {
        // Words don't fill a line to its end
        lines += used <= room ? 1 : Math.ceil(used * 1.15 / room);
        used = 0;
    };
    // A list marker written as text is the start of the text
    for (const run of [...(paragraph.marker || []), ...paragraph.runs]) {
        const runSize = run.fontSize || 12;
        if (run.type === 'text') {
            const wide = run.bold || run.text === run.text.toLocaleUpperCase('tr');
            size = Math.max(size, runSize);
            used += run.text.length * runSize * (wide ? WIDE_LETTER_WIDTH : LETTER_WIDTH);
        } else if (run.type === 'tab') {
            used += FALLBACK_TAB_INTERVAL;
        } else if (run.type === 'break' || run.type === 'pageBreak') {
            size = Math.max(size, runSize);
            endLine();
        } else if (run.type === 'image') {
            pictures += run.height || 0;
        }
    }
    endLine();
    const lineHeight = (size || (paragraph.markRun && paragraph.markRun.fontSize) || 12) * LINE_HEIGHT * Math.max(1, paragraph.lineSpacing || 1);
    return lines * lineHeight + pictures + (paragraph.spaceBefore || 0) + (paragraph.spaceAfter || 0);
}

/**
 * A note start value as the generator uses it: a positive integer, else 1
 * @param {*} value - The parsed document's footnoteStart or endnoteStart
 * @returns {number}
 */
function noteStart(value) {
    return Number.isInteger(value) && value > 0 ? value : 1;
}

// The longest content.xml that can be made: the longest string Chromium and Edge allow. A picture is
// written in full wherever it is shown, so one repeated on hundreds of pages can pass it.
const MAX_XML_LENGTH = 0x1FFFFFE8;

/**
 * The failure of a document whose UDF would be too large, which the page explains
 * @returns {Error}
 */
function outputTooLarge() {
    const error = new Error('The document is too large to convert: its content.xml would pass the size limit.');
    error.code = 'tooLarge';
    return error;
}

// The length in points of a fill-in line drawn where its tab's stop isn't known, and the most spaces one gets
const SHORT_FILL_LINE = 24;
const MAX_FILL_SPACES = 500;
// How much of the way to a stop spaces fill, as the editor may draw them a little wider than worked out,
// and how much of their width they surely take
const SURE_FILL = 0.96;
// The room, in points, left free where whole-point spaces are wider than worked out: a font's hinting can make
// the short text before them that much wider still, beyond the letters known for it (see HINTED_WIDER)
const HINTING_ROOM = 2;
// A stop from this much before the edge of the text to this much past it, in points, counts as one at the
// edge, and is written this much before it (see stopsBeforeEdge)
const EDGE_STOP = { before: 1.5, past: 1, room: 0.5 };
// How far apart, in points, the least and most width of an amount's decimal part may be for its stop to be placed by it:
// in a known font, and in one whose widths are guessed, where the part is as wide in every amount all the same
const MAX_DECIMAL_DOUBT = { known: 4, guessed: 12 };
// How much wider than worked out a text in a known font, and in another one, may be
const WIDEST = 1.03;
const WIDEST_GUESSED = 1.05;
// The formatting that shows on a drawn tab's line: tabs that share it draw one line
const LINE_FORMATTING = ['fontFamily', 'fontSize', 'bold', 'italic', 'underline', 'strike', 'color', 'background', 'superscript', 'subscript'];

// Letter widths of the fonts most petitions are written in, in thousandths of the font size: the regular and
// the bold font's, each width with the characters that have it. They are those of Liberation Serif, Liberation
// Sans and Carlito, which were made as wide as these fonts.
const LETTER_WIDTHS = [
    [/^(?:times|liberation serif)/i, [
        {
            180: "'", 200: '|', 250: ' ,.', 278: '/:;\\ijltıî', 333: '!()-I[]`frİÎ‘’', 350: '•', 389: 'Jsş', 400: '°', 408: '"', 444: '?acezçâ“”',
            469: '^', 480: '{}', 500: '#$*0123456789_bdghknopquvxyğöüû–§', 541: '~', 556: 'FPSŞ', 564: '+<=>', 611: 'ELTZ', 667: 'BCRÇ',
            722: 'ADGHKNOQUVXYwĞÖÜÂÛ', 778: '&m₺', 833: '%', 889: 'M', 921: '@', 944: 'W', 1000: '—…'
        },
        {
            220: '|', 250: ' ,.', 278: "'/\\ilıî", 333: '!()-:;[]`fjt‘’', 350: '•', 389: 'IsİşÎ', 394: '{}', 400: '°', 444: 'cerzç',
            500: '#$*0123456789?J_agovxyğöâ“”–§', 520: '~', 555: '"', 556: 'SbdhknpquŞüû', 570: '+<=>', 581: '^', 611: 'FP', 667: 'BELTZ',
            722: 'ACDNRUVXYwÇÜÂÛ', 778: 'GHKOQĞÖ₺', 833: '&m', 930: '@', 944: 'M', 1000: '%W—…'
        }
    ]],
    [/^(?:arial$|helvetica$|liberation sans$)/i, [
        {
            191: "'", 222: 'ijl‘’', 260: '|', 278: ' !,./:;I[\\]ftİıÎî', 333: '()-`r“”', 334: '{}', 350: '•', 355: '"', 389: '*', 400: '°', 469: '^',
            500: 'Jcksvxyzçş', 556: '#$0123456789?L_abdeghnopquğöüâû–§', 584: '+<=>~', 611: 'FTZ', 667: '&ABEKPSVXYŞÂ', 722: 'CDHNRUwÇÜÛ',
            750: '₺', 778: 'GOQĞÖ', 833: 'Mm', 889: '%', 944: 'W', 1000: '—…', 1015: '@'
        },
        {
            238: "'", 278: ' ,./I\\ijlİıÎî‘’', 280: '|', 333: '!()-:;[]`ft', 350: '•', 389: '*r{}', 400: '°', 474: '"', 500: 'z“”',
            556: '#$0123456789J_aceksvxyçşâ–§', 584: '+<=>^~', 611: '?FLTZbdghnopquğöüû', 667: 'EPSVXYŞ', 722: '&ABCDHKNRUÇÜÂÛ', 750: '₺',
            778: 'GOQwĞÖ', 833: 'M', 889: '%m', 944: 'W', 975: '@', 1000: '—…'
        }
    ]],
    [/^(?:calibri|carlito)$/i, [
        {
            221: "'", 226: ' ', 230: 'ilıî', 239: 'j', 250: ',‘’', 252: '.IİÎ', 268: ':;', 291: '`', 303: '()', 305: 'f', 306: '-', 307: '[]',
            314: '{}', 319: 'J', 326: '!', 335: 't', 339: '°', 349: 'r', 386: '/\\', 391: 'sş', 395: 'z', 401: '"', 418: '“”', 420: 'L', 423: 'cç',
            433: 'x', 452: 'v', 453: 'y', 455: 'k', 459: 'FSŞ', 460: '|', 463: '?', 468: 'Z', 471: 'gğ', 479: 'aâ', 487: 'TY', 488: 'E',
            498: '#*+<=>^_e~–•§', 507: '$0123456789₺', 517: 'P', 519: 'X', 520: 'K', 525: 'bdhnpquüû', 527: 'oö', 533: 'CÇ', 543: 'R', 544: 'B',
            567: 'V', 579: 'AÂ', 615: 'D', 623: 'H', 631: 'GĞ', 642: 'UÜÛ', 646: 'N', 662: 'OÖ', 673: 'Q', 682: '&', 690: '…', 715: '%w', 799: 'm',
            855: 'M', 890: 'W', 894: '@', 905: '—'
        },
        {
            226: ' ', 233: "'", 246: 'ilıî', 255: 'j', 258: ',‘’', 267: '.IİÎ', 276: ':;', 300: '`', 306: '-', 312: '()', 316: 'f', 325: '[]',
            326: '!', 331: 'J', 342: '°', 344: '{}', 347: 't', 355: 'r', 397: 'z', 399: 'sş', 418: 'cç', 423: 'L', 430: '/\\', 435: '“”', 438: '"',
            459: 'Fx', 463: '?', 473: 'SvŞ', 474: 'gyğ', 475: '|', 478: 'Z', 480: 'k', 488: 'E', 494: 'aâ', 495: 'T', 498: '#*+<=>^_~–•§', 503: 'e',
            507: '$0123456789₺', 520: 'Y', 529: 'CÇ', 532: 'P', 537: 'bdhnpquüû', 538: 'oö', 547: 'K', 551: 'X', 561: 'B', 563: 'R', 591: 'V',
            606: 'AÂ', 630: 'D', 631: 'H', 637: 'GĞ', 653: 'UÜÛ', 659: 'N', 676: 'OÖ', 686: 'Q', 705: '&', 711: '…', 729: '%', 745: 'w', 813: 'm',
            874: 'M', 898: '@', 905: '—', 906: 'W'
        }
    ]]
].map(([name, styles]) => [name, styles.map(widths => new Map(Object.entries(widths)
    .flatMap(([width, letters]) => Array.from(letters, letter => [letter, Number(width) / 1000]))))]);
const CAPITAL_WIDTH = 0.74;

// The letters that the hinting of these fonts makes a point wider than their rounded width, by font size, where a
// short label holds enough of them to matter: the regular and the bold font's, as Java draws them in Liberation Sans and Serif
const HINTED_WIDER = [
    [/^(?:arial$|helvetica$|liberation sans$)/i, [{ 9: 'vyCDFHNRUWYZÇÜmf', 10: 'ijlcçMTm' }, { 9: '?bdghnopquğöüûBCDFHKLNRUWZÇÜ' }]],
    [/^(?:times|liberation serif)/i, [{}, { 11: 'ilıîkszşehnuüûBCOQSWÇÖŞm', 14: 'ksşeIİ' }]]
];

// The width all letters of a typewriter font have
const EQUAL_WIDTHS = [[/^(?:courier|liberation mono)/i, 0.6], [/^consolas/i, 0.55]];

// How much wider or narrower than Times New Roman's the text of other fonts is, and the width of their
// space at most and at least. A font not listed may be replaced by any other, so its space is taken as wide.
const FONT_WIDTHS = [
    [/georgia|garamond|cambria/i, { text: 1.1, space: 0.25, leastSpace: 0.22 }],
    [/tahoma/i, { text: 1.15, space: 0.32, leastSpace: 0.29 }],
    [/arial|helvetica|segoe/i, { text: 1.15, space: 0.32, leastSpace: 0.22 }],
    [/verdana/i, { text: 1.35, space: 0.36, leastSpace: 0.34 }],
    [/courier|mono/i, { text: 1.35, space: 0.61, leastSpace: 0.54 }]
];
const OTHER_FONT_WIDTHS = { text: 1.15, space: 0.32, leastSpace: 0.22 };

/**
 * The letter widths of a parsed item's font
 * @param {Object} item - A parsed item
 * @returns {{letters: {get: function(string): (number|undefined)}, text: number, space: number, leastSpace: number, known: boolean}} known is false for a font
 *   LETTER_WIDTHS doesn't have, measured as Times New Roman times text
 */
function fontWidths(item) {
    const family = (item.fontFamily || 'Times New Roman').trim();
    const style = item.bold ? 1 : 0;
    const equal = EQUAL_WIDTHS.find(([name]) => name.test(family));
    if (equal) return { letters: { get: () => equal[1] }, text: 1, space: equal[1], leastSpace: equal[1], known: true };
    const listed = LETTER_WIDTHS.find(([name]) => name.test(family));
    if (listed) {
        const space = listed[1][style].get(' ');
        return { letters: listed[1][style], text: 1, space, leastSpace: space, known: true };
    }
    const other = FONT_WIDTHS.find(([name]) => name.test(family));
    return { letters: LETTER_WIDTHS[0][1][style], ...(other ? other[1] : OTHER_FONT_WIDTHS), known: false };
}

/**
 * How wide an item is on its line, in points, at least and at most: closely for a font in
 * LETTER_WIDTHS, which the editor's own rounding may still change a little
 * @param {Object} item - A parsed item other than a tab or break
 * @returns {{least: number, most: number}}
 */
function estimatedWidth(item) {
    if (item.type === 'image') {
        const width = item.data ? Number(item.width) || 0 : 0;
        return { least: width, most: width };
    }
    if (item.type !== 'text') return { least: 0, most: 10 };
    const { letters, text, known } = fontWidths(item);
    let sum = 0;
    let sure = known;
    for (const letter of item.text) {
        const width = letters.get(letter);
        if (width === undefined) sure = false;
        sum += width ?? CAPITAL_WIDTH;
    }
    const width = sum * (item.fontSize || 12) * text;
    // The editor draws a superscript or subscript smaller
    const least = item.superscript || item.subscript ? 0.5 : sure ? 0.97 : 0.75;
    return { least: width * least, most: width * (sure ? WIDEST : WIDEST_GUESSED) };
}

/**
 * How wide an item may be on its line in the editor, in points, at least and at most: Java Swing, whose
 * styled document the UDF is, draws each letter a whole number of points wide unless it is told
 * otherwise, and which of the two the editor does isn't known
 * @param {Object} item - A parsed item other than a tab or break
 * @returns {{least: number, most: number}}
 */
function editorWidth(item) {
    const { least, most } = estimatedWidth(item);
    if (item.type !== 'text') return { least, most };
    return { least: Math.min(least, roundedWidth(item)), most: Math.max(most, wholePointWidth(item)) };
}

/**
 * How wide a text is with each letter's width rounded to whole points
 * @param {Object} item - A parsed text item
 * @returns {number}
 */
function roundedWidth(item) {
    const { letters, text } = fontWidths(item);
    const size = (item.fontSize || 12) * text;
    return Array.from(item.text).reduce((sum, letter) => sum + Math.round((letters.get(letter) ?? CAPITAL_WIDTH) * size), 0);
}

/**
 * How wide a text is at most with each letter a whole number of points wide, those the font's hinting widens included
 * @param {Object} item - A parsed text item
 * @returns {number}
 */
function wholePointWidth(item) {
    const font = HINTED_WIDER.find(([name]) => name.test((item.fontFamily || 'Times New Roman').trim()));
    const wider = font && font[1][item.bold ? 1 : 0][Math.round(item.fontSize || 12)];
    return roundedWidth(item) + (wider ? Array.from(item.text).filter(letter => wider.includes(letter)).length : 0);
}

/**
 * The last position, to a tenth of a point, at which text surely still ends on its line
 * @param {number} width - The width of the lines, in points, their right indent included
 * @param {number} rightIndent
 * @returns {number}
 */
function lastStopPosition(width, rightIndent) {
    return Math.floor((Math.floor(width) - rightIndent - EDGE_STOP.room) * 10) / 10;
}

/**
 * A paragraph's stops with the one at the right edge of its lines just before that edge. The width is a
 * fraction of a point, and positions are written to a tenth, so a stop at the margin can be written
 * a hair past the last place the line has, or past it once the editor drops that fraction, and the text
 * that ends there would wrap, and so would a tab that ends a line there, as a blank's does. Stops farther past
 * the margin are looked at with the text that ends there (see stopsWithinEdge).
 * @param {Array<{position: number, alignment: number, leader: number}>} stops - In position order
 * @param {number} width - The width of the lines, in points, their right indent included
 * @param {number} rightIndent
 * @returns {Array<{position: number, alignment: number, leader: number}>}
 */
function stopsBeforeEdge(stops, width, rightIndent) {
    const edge = width - rightIndent;
    const last = stops.findLastIndex(({ position }) => position >= edge - EDGE_STOP.before && position <= edge + EDGE_STOP.past);
    if (last < 0) return stops;
    const position = lastStopPosition(width, rightIndent);
    if (stops[last].position <= position || position <= (last > 0 ? stops[last - 1].position : 0)) return stops;
    return stops.map((stop, i) => (i === last ? { ...stop, position } : stop));
}

/**
 * How wide items are together, in points, at least and at most (see editorWidth)
 * @param {Array<Object>} items - Parsed items
 * @returns {{least: number, most: number}}
 */
function widthOfItems(items) {
    return items.map(editorWidth).reduce((sum, { least, most }) => ({ least: sum.least + least, most: sum.most + most }), { least: 0, most: 0 });
}

/**
 * Which stop each tab of a paragraph leads to, as far as the estimated widths tell
 * @param {Array<Object>} items - Parsed items
 * @param {Array<Object>} stops - In position order
 * @param {{start: number, left: number, right: number}} line - Where the first line and the others start, and where they end
 * @returns {Array<{sure: boolean, first: number, last: number, before: number, least: number, text: Array<Object>, width: {least: number, most: number}}>}
 *   Per tab whether it surely leads to one stop, the first and the last it may lead to, how far the line reaches before it at most and at least, and
 *   the items up to the next tab or line break with their width. Where the line has wrapped or passed its
 *   stops it may be any stop, after nothing.
 */
function tabUses(items, stops, { start, left, right }) {
    const uses = [];
    const isEnd = ({ type }) => ['tab', 'break', 'pageBreak'].includes(type);
    // How far the line reaches, null once that isn't known
    let reach = { least: start, most: start };
    for (let i = 0; i < items.length;) {
        const { type } = items[i];
        if (type === 'break' || type === 'pageBreak') reach = { least: left, most: left };
        let next = isEnd(items[i]) ? i + 1 : i;
        const from = next;
        while (next < items.length && !isEnd(items[next])) next++;
        const text = items.slice(from, next);
        const width = widthOfItems(text);
        i = next;
        if (type !== 'tab') {
            reach = reach && { least: reach.least + width.least, most: reach.most + width.most };
        } else {
            const first = reach ? stops.findIndex(({ position }) => position > reach.least) : -1;
            const last = reach ? stops.findIndex(({ position }) => position > reach.most) : -1;
            const known = first >= 0 && last >= 0;
            uses.push({ sure: known && first === last, first: known ? first : 0, last: known ? last : stops.length - 1, before: known ? reach.most : 0,
                least: known ? reach.least : 0, text, width });
            // Text at a stop may reach past it by its width, or half of it, or, with no room before it, from where the line was
            const ends = known ? stops.slice(first, last + 1).map(({ position, alignment }) => {
                const past = [1, 0.5, 0, 1][alignment];
                return { least: position + (alignment === DECIMAL_TAB ? 0 : width.least * past),
                    most: Math.max(position + width.most * past, alignment === 0 ? 0 : reach.most + width.most) };
            }) : [];
            reach = known ? { least: Math.min(...ends.map(({ least }) => least)), most: Math.max(...ends.map(({ most }) => most)) } : null;
        }
        if (reach && reach.most > right) reach = null;
    }
    return uses;
}

/**
 * How wide the part of a text at a decimal stop is that stands past the stop in Word: from the decimal comma on, or
 * from the number's end where it has none. Only a text with one amount as Turkish writes it (4.462,08 TL, 92,40, 1.250 TL)
 * tells; in an English amount, a date or a clause number the points mean something else, and 1,250 may be an English one.
 * @param {Array<Object>} items - The text's items
 * @returns {?number} Points; null when there is no such amount, or the width is too uncertain
 */
function decimalPartWidth(items) {
    if (!items.every(({ type }) => type === 'text')) return null;
    const text = items.map(item => item.text).join('');
    const numbers = [...text.matchAll(/\d[\d.,]*/g)];
    if (numbers.length !== 1) return null;
    const amount = /^(\d{1,3}(?:\.\d{3})+|\d+)(?:,\d*)?$/.exec(numbers[0][0]);
    if (!amount || /^[1-9]\d{0,2},\d{3}$/.test(numbers[0][0])) return null;

    let skipped = numbers[0].index + amount[1].length;
    const part = [];
    for (const item of items) {
        const rest = item.text.slice(skipped);
        skipped = Math.max(0, skipped - item.text.length);
        if (rest) part.push({ ...item, text: rest });
    }
    const { least, most } = widthOfItems(part);
    const known = part.every(item => fontWidths(item).known);
    if (most - least > (known ? MAX_DECIMAL_DOUBT.known : MAX_DECIMAL_DOUBT.guessed)) return null;
    return part.reduce((sum, item) => sum + estimatedWidth(item).most / (fontWidths(item).known ? WIDEST : WIDEST_GUESSED), 0);
}

/**
 * A paragraph's stops with its decimal ones written as right stops where the amounts at them end, so that they line up at
 * the comma. Which character the editor lines text up at isn't documented: Java Swing, whose styled document the UDF
 * is, takes the first point, which parts the thousands of a Turkish amount. A stop stays a decimal one where a text at
 * it isn't such an amount, or two of them end at different distances from it.
 * @param {Array<Object>} stops - In position order: the paragraph's own, then the default ones
 * @param {number} own - How many are its own
 * @param {Array<Object>} uses - See tabUses
 * @returns {Array<Object>}
 */
function decimalStopsAtEnd(stops, own, uses) {
    let result = stops;
    for (let i = 0; i < own; i++) {
        if (stops[i].alignment !== DECIMAL_TAB) continue;
        const here = uses.filter(({ first, last, text }) => first <= i && i <= last && text.some(item => item.type !== 'text' || item.text.trim() !== ''));
        if (here.length === 0 || here.some(({ sure }) => !sure)) continue;
        const parts = here.map(({ text }) => decimalPartWidth(text));
        if (parts.includes(null) || Math.max(...parts) - Math.min(...parts) > EDGE_STOP.room) continue;
        const position = Math.round((stops[i].position + Math.max(...parts)) * 10) / 10;
        if (i + 1 < own && position >= stops[i + 1].position) continue;
        const moved = { ...stops[i], position, alignment: RIGHT_TAB };
        // A default stop the text runs over is none for the tab after it
        result = result.filter((stop, k) => k < own || stop.position > position).map(stop => (stop === stops[i] ? moved : stop));
    }
    return result;
}

/**
 * A paragraph's stops with those moved inside the edge of its lines at which text would end past it. Word lets the text at a right
 * stop end in the margin, as in the headers of its English template, but an editor that wraps at the edge
 * sets it on a line of its own, at the left. A centered stop is moved as far as the half of its text past it needs. One
 * stays where the text doesn't fit on the line anyway, or where another stop is in the way; so does a left stop.
 * @param {Array<Object>} stops - In position order
 * @param {Array<Object>} uses - See tabUses
 * @param {number} width - The width of the lines, in points, their right indent included
 * @param {number} rightIndent
 * @returns {Array<Object>}
 */
function stopsWithinEdge(stops, uses, width, rightIndent) {
    const edge = lastStopPosition(width, rightIndent);
    const result = [...stops];
    result.forEach((stop, i) => {
        if (stop.alignment === 0) return;
        const here = uses.filter(({ first, last }) => first <= i && i <= last);
        // Without knowing which stop a text is at, its half says nothing about this one
        const certain = here.filter(({ sure }) => sure);
        const half = stop.alignment === CENTER_TAB ? Math.max(0, ...(stop.position > edge ? here : certain).map(use => use.width.most / 2)) : 0;
        const position = Math.floor((edge - half) * 10) / 10;
        if (here.length === 0 || stop.position <= position || position <= (i > 0 ? result[i - 1].position : 0)) return;
        if (here.some(({ before, least, width }) => before >= position || least + width.least > edge)) return;
        result[i] = { ...stop, position };
    });
    return result;
}

/**
 * How wide the text after each tab is at most, up to the next tab or line break
 * @param {Array<Object>} items - Parsed items
 * @returns {Array<number>} By item, in points
 */
function widthsToNextTab(items) {
    const widths = new Array(items.length).fill(0);
    let width = 0;
    for (let i = items.length - 1; i >= 0; i--) {
        widths[i] = width;
        width = ['tab', 'break', 'pageBreak'].includes(items[i].type) ? 0 : width + editorWidth(items[i]).most;
    }
    return widths;
}

/**
 * What stands around each item on its line, up to the line breaks
 * @param {Array<Object>} items - Parsed items
 * @returns {{labelled: Array<boolean>, followed: Array<boolean>}} By item: whether it is, or stands after, an
 *   underlined, struck or highlighted text, a label such as an underlined DAVACI, whose tabs lead
 *   to its colon or value rather than draw a line to write on; and whether text or a picture comes after it
 */
function lineNeighbors(items) {
    const shows = item => item.type === 'text' ? item.text.trim() !== '' : !['tab', 'break', 'pageBreak'].includes(item.type);
    const ends = item => item.type === 'break' || item.type === 'pageBreak';
    const labelled = new Array(items.length).fill(false);
    const followed = new Array(items.length).fill(false);
    for (let i = 0, seen = false; i < items.length; i++) {
        if (ends(items[i])) seen = false;
        else if (shows(items[i]) && (items[i].underline || items[i].strike || items[i].background)) seen = true;
        labelled[i] = seen;
    }
    for (let i = items.length - 1, seen = false; i >= 0; i--) {
        if (ends(items[i])) seen = false;
        followed[i] = seen;
        if (shows(items[i])) seen = true;
    }
    return { labelled, followed };
}

/**
 * Whether a tab goes on with the line another one draws
 * @param {Object} tab - A drawn tab
 * @param {Object} next - The item after it
 * @returns {boolean}
 */
function isSameLine(tab, next) {
    return isDrawnTab(next) && LINE_FORMATTING.every(name => (tab[name] || null) === (next[name] || null));
}

/**
 * The places a line may reach, parted at the tab stops in them: from each, a tab leads to one stop
 * @param {Array<{least: number, most: number}>} places - In points
 * @param {Array<{position: number}>} stops - In position order
 * @returns {Array<{least: number, most: number}>}
 */
function splitAtStops(places, stops) {
    return places.flatMap(({ least, most }) => {
        const edges = [least, ...stops.map(({ position }) => position).filter(position => position > least && position <= most)];
        return edges.map((edge, i) => ({ least: edge, most: i + 1 < edges.length ? edges[i + 1] : most }));
    });
}

/**
 * Where the text after a tab starts, which reaches back from a centered, right or decimal stop
 * @param {{position: number, alignment: number}} stop - The tab's stop
 * @param {number} most - How far the line reaches before the tab at most
 * @param {number} right - Where the paragraph's lines end
 * @param {number} following - How wide the text after the tab is at most
 * @returns {number}
 */
function startAtStop(stop, most, right, following) {
    const reach = following * (stop.alignment === 0 ? 0 : stop.alignment === 1 ? 0.5 : 1);
    return Math.min(stop.position, Math.max(right, most)) - reach;
}

/**
 * The places a tab without spaces leads to
 * @param {Array<{least: number, most: number}>} places - Parted at the stops, as splitAtStops gives them, or
 *   past them by the spaces of a short line
 * @param {Array<Object>} stops
 * @param {number} right - Where the paragraph's lines end
 * @param {number} following - How wide the text after the tab is at most
 * @returns {?Array<{least: number, most: number, aligned: boolean, textEnd: ?number}>} aligned where the stop isn't
 *   a left one; textEnd where text after the tab ends at a right stop, whatever its width; null where a stop isn't known
 */
function placesAfterTab(places, stops, right, following) {
    const result = [];
    for (const { least, most } of splitAtStops(places, stops)) {
        // The far edge of a part is the stop itself, which the line hasn't reached in it
        const stop = stops.find(({ position }) => position > least);
        if (!stop) return null;
        const end = startAtStop(stop, most, right, following);
        // Text too wide for the room before its stop starts somewhere from here to the stop
        const place = end > most || stop.alignment === 0
            ? { least: end, most: end, aligned: stop.alignment !== 0, textEnd: stop.alignment === 2 ? end + following : null }
            : { least, most: Math.max(stop.position, most), aligned: true, textEnd: null };
        if (!result.some(other => ['least', 'most', 'aligned', 'textEnd'].every(name => other[name] === place[name]))) result.push(place);
    }
    return result;
}

/**
 * The spaces that draw the line of tabs in a row, which one tab after them then leads to the last one's stop.
 * With text after the line, that has to be so from every place it may start at, and for spaces a
 * little narrower or wider than worked out, or a whole number of points wide.
 * @param {Object} tab - The first of the tabs
 * @param {Object} line
 * @param {Array<{least: number, most: number}>} line.places - Where it may start, parted at the stops (see splitAtStops)
 * @param {Array<Object>} line.stops - The paragraph's stops
 * @param {number} line.count - How many tabs
 * @param {number} line.right - Where the paragraph's lines end
 * @param {number} line.following - How wide the text after the last tab is at most
 * @param {boolean} line.followed - Whether text or a picture comes after it on its line
 * @returns {?{spaces: number, count: number, places: Array<{least: number, most: number, aligned: boolean}>}} null if no number of
 *   spaces does it
 */
function lineSpaces(tab, { places, stops, count, right, following, followed }) {
    const { space, leastSpace } = fontWidths(tab);
    const size = tab.fontSize || 12;
    // The editor may draw each space a whole number of points wide (see editorWidth)
    const [whole, leastWhole] = [Math.round(space * size), Math.round(leastSpace * size)];
    let fewest = 1;
    let most = MAX_FILL_SPACES;
    const ends = [];
    for (const place of places) {
        const first = stops.findIndex(({ position }) => position > place.least);
        const last = first < 0 ? null : stops[first + count - 1];
        if (!last) return null;
        // The stops passed: a leader or an alignment there would show, and past the right edge the line wraps
        const passed = stops.slice(first, first + count - 1);
        if (passed.some(({ position, alignment, leader }) => alignment !== 0 || leader !== 0 || position >= right)) return null;
        const end = startAtStop(last, place.most, right, following);
        const room = end - place.most;
        most = Math.min(most, Math.floor(room * SURE_FILL / (space * size)));
        if (whole > space * size) most = Math.min(most, Math.floor((room - HINTING_ROOM) / whole));
        if (passed.length > 0 && followed) {
            const distance = passed[passed.length - 1].position - place.least;
            fewest = Math.max(fewest, Math.ceil(distance / (leastSpace * SURE_FILL * size)), Math.floor(distance / leastWhole) + 1);
        }
        ends.push({ least: end, most: end, aligned: last.alignment !== 0 });
    }
    return most >= fewest ? { spaces: most, count, places: ends } : null;
}

/** A page number's font size, as a whole number (see UdfGenerator.pageNumberAttrs) */
function pageNumberSize(fontSize) {
    return Math.max(1, Math.round(fontSize || 12));
}

/**
 * A footer's paragraphs with an empty line at the end for the page number, which the editor draws over the
 * footer's last line. An empty paragraph that ends the footer already is that line.
 * @param {Array<Object>} paragraphs
 * @param {Object} pageNumber - Its run formatting
 * @returns {Array<Object>}
 */
function withPageNumberLine(paragraphs, { fontFamily, fontSize }) {
    const last = paragraphs[paragraphs.length - 1];
    const isEmpty = last && !last.numbering && last.runs.length === 0;
    // A little higher than the number, which stands clear of the line's lower edge
    const line = { type: 'paragraph', runs: [], alignment: 'center', markRun: { fontFamily, fontSize: pageNumberSize(fontSize) + 2 } };
    return [...(isEmpty ? paragraphs.slice(0, -1) : paragraphs), line];
}

/**
 * A run as it can be read on what is written behind it (see UdfGenerator.buildContentAttrs)
 * @param {Object} run - Run data; its backdrop is the color Word draws behind it that isn't
 *   written, '' for one that isn't known
 * @param {?string} written - The fill it is written on, null for the page
 * @returns {Object} run itself, or a copy with a background or without its color
 */
function readableRun(run, written) {
    if (run.backdrop === undefined || !run.color || run.background) return run;
    const contrast = contrastRatio(run.color, written || '#FFFFFF');
    if (contrast >= MIN_CONTRAST) return run;
    if (run.backdrop === '') return { ...run, color: null };
    return contrastRatio(run.color, run.backdrop) > contrast * 1.5 ? { ...run, background: run.backdrop } : run;
}

// The contrast (WCAG 2.x, 1 to 21) below which text is hard to make out on its background
const MIN_CONTRAST = 2;

class UdfGenerator {
    constructor() {
        this.maxXmlLength = MAX_XML_LENGTH; // Tests lower it instead of building huge documents
        this.imageLength = 0; // How much picture data has been written, in characters
        this.content = '';
        this.pageSetup = {};
        this.defaultTabStop = FALLBACK_TAB_INTERVAL; // Points between the default tab stops (see withDefaultTabStops)
        this.elements = [];
        this.currentOffset = 0;
        this.collectedFootnotes = []; // Store footnotes to append at end
        // The next automatic footnote's number (null before the first), the section of the last one, and the
        // document's numbering, for a reference without its section's; endnotes are numbered on their own
        this.footnoteCount = { next: null, section: 0, document: { format: 'decimal', start: 1 } };
        this.endnoteCount = { next: null, section: 0, document: { format: 'lowerRoman', start: 1 } };
        this.collectedEndnotes = []; // Endnotes, appended after everything else
        this.pendingPageBreak = false; // A section break or page break before waiting for what follows it
        this.background = ''; // The page's background picture (<bgImage>), '' without one
        this.bodyStart = 0; // How many elements come before the body's (the header)
        this.xml = null; // The content.xml the last generate() zipped, for the editor checks (js/editor-checks.js)
    }

    /**
     * Generate UDF file from parsed document
     * @param {Object} document - Parsed document from DocxParser
     * @returns {Promise<Blob>} UDF file as Blob
     * @throws {Error} With code 'tooLarge' when the content.xml would be longer than maxXmlLength
     */
    async generate(document) {
        // Reset state
        this.content = '';
        this.imageLength = 0;
        this.background = '';
        this.elements = [];
        this.currentOffset = 0;
        this.collectedFootnotes = [];
        this.collectedEndnotes = [];
        this.footnoteCount = { next: null, section: 0, document: { format: document.footnoteFormat || 'decimal', start: document.footnoteStart } };
        this.endnoteCount = { next: null, section: 0, document: { format: document.endnoteFormat || 'lowerRoman', start: document.endnoteStart } };
        this.pageSetup = document.pageSetup || {};
        this.defaultTabStop = document.defaultTabStop >= 1 / 20 ? document.defaultTabStop : FALLBACK_TAB_INTERVAL;
        this.background = this.generateBackground(document.pageBackground);
        this.imageLength += this.background.length;

        // Header text and pictures come first in the content, before the body (UDF: <header> is the first element)
        if (document.header) {
            this.elements.push(this.headerFooterElement('header', document.header));
        }
        const headerLength = this.content.length;

        // Process all document elements. A block-level page break (a section break, or a paragraph's
        // page break before) is written when the next paragraph or table is: one that ends the
        // document writes none.
        this.pendingPageBreak = false;
        this.bodyStart = this.elements.length;
        for (const element of document.elements) {
            if (element.type === 'pageBreak') {
                this.pendingPageBreak = true;
                continue;
            }
            if (element.type === 'paragraph' || element.type === 'table') this.writePendingPageBreak();
            if (element.type === 'paragraph') {
                this.processParagraph(element);
            } else if (element.type === 'table') {
                this.processTable(element);
            }
        }
        this.pendingPageBreak = false;

        // Append footnotes section at the end if there are any
        if (this.collectedFootnotes.length > 0) {
            this.appendNotesSection(this.collectedFootnotes);
        }

        // Endnotes go after everything else, where Word puts them
        if (this.collectedEndnotes.length > 0) {
            this.appendNotesSection(this.collectedEndnotes);
        }

        // Ensure the body has at least one paragraph
        if (this.content.length === headerLength) {
            this.content += '\u200B'; // Zero-width space
            this.elements.push(`<paragraph Alignment="0" LeftIndent="0.0" RightIndent="0.0"><content startOffset="${this.currentOffset}" length="1" family="Times New Roman" size="12" /></paragraph>`);
            this.currentOffset += 1;
        }

        // Footer text and pictures come last, after the body and the notes (UDF: <footer> is the last element)
        if (document.footer || document.pageNumber) {
            this.elements.push(this.headerFooterElement('footer', document.footer || [], document.pageNumber));
        }

        // Generate final XML, kept so the page can scan exactly what was downloaded
        const xml = this.generateXml();
        this.xml = xml;

        // Create ZIP file with content.xml
        const zip = new JSZip();
        zip.file('content.xml', xml);

        return await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
    }

    /**
     * Process a paragraph element
     * @param {Object} paragraph - Parsed paragraph
     */
    processParagraph(paragraph) {
        // Page breaks and nothing that becomes text: only the breaks are written, after the empty
        // list item Word numbers there, if it is one
        if (holdsOnlyPageBreaks(paragraph)) {
            if (paragraphIsWritten(paragraph)) {
                this.processParagraph({ ...paragraph, runs: paragraph.runs.filter(run => run.type !== 'pageBreak') });
            }
            for (const run of paragraph.runs) {
                if (run.type === 'pageBreak') this.writePageBreak();
            }
            return;
        }

        const paraContent = [];
        const paraElements = [];
        let paraOffset = this.currentOffset;
        let afterPageBreak = false;
        const items = this.runsWithMarker(paragraph);
        paragraph = this.withRoomForStops(paragraph, items);
        let paraProps = paragraph;

        // Process runs
        const stops = this.writtenTabStops(items, paragraph);
        for (const run of this.drawnRuns(items, paragraph, { stops })) {
            if (run.type === 'text') {
                const text = run.text;
                const attrs = this.buildContentAttrs(run);
                paraElements.push(`<content startOffset="${this.currentOffset}" length="${text.length}" ${attrs} />`);
                paraContent.push(text);
                this.currentOffset += text.length;
            } else if (run.type === 'tab') {
                paraElements.push(`<tab startOffset="${this.currentOffset}" length="1" ${this.fontAttrs(run)} />`);
                paraContent.push('\t');
                this.currentOffset += 1;
            } else if (run.type === 'image') {
                if (run.data) {
                    paraElements.push(this.imageElement(run));
                    paraContent.push('\uFFFC'); // Object replacement character
                    this.currentOffset += 1;
                }
            } else if (run.type === 'break') {
                // Reference the newline so the element tree keeps the break, in its run's font and size
                paraElements.push(`<content startOffset="${this.currentOffset}" length="1" ${this.fontAttrs(run)} />`);
                paraContent.push('\n');
                this.currentOffset += 1;
            } else if (run.type === 'pageBreak') {
                // Write the runs before the break as a paragraph of their own
                this.content += paraContent.join('');
                const emittedFragment = paraElements.length > 0;
                if (emittedFragment) {
                    this.elements.push(this.buildParagraphElement(paraProps, paraElements, { stops }));
                }

                this.writePageBreak();

                // Runs after the break continue in a new paragraph on the next page.
                // It is the same Word paragraph, so it must not start another list
                // item or repeat the first-line indent or the space above.
                paraContent.length = 0;
                paraElements.length = 0;
                afterPageBreak = true;
                if (emittedFragment) {
                    paraProps = { ...paragraph, numbering: null, firstLineIndent: 0, spaceBefore: 0 };
                }
            } else if (run.type === 'footnoteRef' || run.type === 'endnoteRef') {
                // Only the superscript mark goes in the text, in its run's formatting; the note is appended later.
                // A custom-marked note has none: its mark is the run that follows.
                const mark = this.collectNote(run);
                if (mark) {
                    paraElements.push(`<content startOffset="${this.currentOffset}" length="${mark.length}" ${this.buildContentAttrs(run)} />`);
                    paraContent.push(mark);
                    this.currentOffset += mark.length;
                }
            }
        }

        // If paragraph is empty, add placeholder (unless it ends with a page break)
        if (paraContent.length === 0) {
            if (afterPageBreak) return;
            paraContent.push('\u200B'); // Zero-width space
            // In the paragraph mark's font and size, which set the empty line's height in Word
            paraElements.push(`<content startOffset="${this.currentOffset}" length="1" ${this.fontAttrs(paragraph.markRun)} />`);
            this.currentOffset += 1;
        }

        this.content += paraContent.join('');
        this.elements.push(this.buildParagraphElement(paraProps, paraElements, { stops }));
    }

    /**
     * A paragraph's runs, with its list marker's (see DocxParser.assignListGroups) before them when
     * the marker is written as text. It stays with the item's text: after a page break the paragraph
     * starts with, which in a table cell is only a line break inside the item.
     * @param {Object} paragraph - Parsed paragraph
     * @param {boolean} [inCell] - Whether the paragraph is in a table cell
     * @returns {Array<Object>}
     */
    runsWithMarker({ runs, marker }, inCell = false) {
        if (!marker) return runs;
        const start = inCell ? 0 : Math.max(runs.findIndex(run => run.type !== 'pageBreak'), 0);
        return [...runs.slice(0, start), ...marker, ...runs.slice(start)];
    }

    /**
     * Write header or footer paragraphs, with their text and pictures added to the content at
     * the current offset, as body paragraphs are: a picture is an <image> covering one U+FFFC
     * @param {'header'|'footer'} tag - The element to write
     * @param {Array<Object>} paragraphs - Parsed paragraphs, holding only text, tabs, line breaks and pictures
     * @param {Object|null} [pageNumber] - The page number's formatting, for a footer that shows one
     * @returns {string} The <header> or <footer> element
     */
    headerFooterElement(tag, paragraphs, pageNumber = null) {
        const bodyElements = this.elements;
        this.elements = [];
        try {
            const written = pageNumber ? withPageNumberLine(paragraphs, pageNumber) : paragraphs;
            for (const paragraph of written) this.processParagraph(paragraph);
            return `<${tag}${pageNumber ? this.pageNumberAttrs(pageNumber) : ''}>${this.elements.join('')}</${tag}>`;
        } finally {
            this.elements = bodyElements;
        }
    }

    /**
     * The attributes that make the UYAP editor number the pages: Docs.md's own example, whose specification puts
     * the number alone at the bottom of the page, centered. The size is a whole number, as in the example: the
     * editor is reported not to open a file with a fraction there.
     * @param {Object} pageNumber - Its run formatting
     * @returns {string}
     */
    pageNumberAttrs({ bold, italic, fontFamily, fontSize, color }) {
        return ` pageNumber-spec="BSP32_40" pageNumber-fontBold="${Boolean(bold)}" pageNumber-fontItalic="${Boolean(italic)}" ` +
            `pageNumber-fontFace="${escapeXml(fontFamily || 'Times New Roman')}" pageNumber-fontSize="${pageNumberSize(fontSize)}" ` +
            `pageNumber-color="${this.hexToRgbInt(color || '#000000')}"`;
    }

    /**
     * Write the block-level page break waiting for the paragraph or table about to be written (see
     * generate), as a manual page break is. None before the body's first element, which already
     * starts the first page, nor right after a page break, which would add a blank page.
     */
    writePendingPageBreak() {
        if (!this.pendingPageBreak) return;
        this.pendingPageBreak = false;
        if (this.elements.length === this.bodyStart || this.elements[this.elements.length - 1] === '<page-break />') return;
        this.writePageBreak();
    }

    /**
     * Write a manual page break, after the footnotes collected on the page it ends
     */
    writePageBreak() {
        if (this.collectedFootnotes.length > 0) {
            this.appendNotesSection(this.collectedFootnotes);
            this.collectedFootnotes = []; // Clear for next page
        }

        this.elements.push('<page-break />');
    }

    /**
     * Number a footnote or endnote reference and keep its text and paragraphs for the notes section.
     * Footnotes and endnotes are numbered separately, in reference order (w:id can be
     * non-contiguous), from the start value of the first note's section, each in its section's number
     * format (by default footnotes 1, 2, 3 and endnotes i, ii, iii). Footnotes start again in a section
     * whose numbering says so (eachSection); endnotes are all together at the end, so theirs go on. A custom-marked reference (customMark) gets no
     * number and doesn't advance the count, as in Word: its mark is the body's following run,
     * and its note's text starts with the mark the note holds.
     * @param {Object} run - A footnoteRef or endnoteRef item
     * @returns {string} The reference mark; empty for a custom-marked reference
     */
    collectNote(run) {
        const endnote = run.type === 'endnoteRef';
        let mark = '';
        if (!run.customMark) {
            const count = endnote ? this.endnoteCount : this.footnoteCount;
            const { format, start, eachSection, section } = run.numbering || count.document;
            if (count.next === null || (!endnote && eachSection && section !== count.section)) count.next = noteStart(start);
            count.section = section;
            mark = this.formatNoteNumber(count.next++, format);
        }
        (endnote ? this.collectedEndnotes : this.collectedFootnotes)
            .push({ number: mark, text: run.content, paragraphs: run.paragraphs });
        return mark;
    }

    /**
     * Write a note number in a Word number format
     * @param {number} number - A positive integer
     * @param {string} format - decimal, lowerRoman, upperRoman, lowerLetter, upperLetter or chicago;
     *   anything else is decimal
     * @returns {string}
     */
    formatNoteNumber(number, format) {
        return formatNumber(number, format); // The shared helper in utils.js
    }

    /**
     * A note's number in front of its text, as the superscript "<number> ": without the space
     * before the note's own tab, or when nothing follows, and without a full stop, as Word shows none. It takes the formatting of the note's own mark, or
     * without one the font of its first text. None for a custom-marked note, whose text starts with its
     * mark, nor for one that shows its number in its text: at Word's own mark, or typed at its start.
     * @param {{number: string, paragraphs: Array<Object>}} note - See appendNotesSection
     * @returns {Array<Object>} A text item, or none
     */
    leadingNumber({ number, paragraphs }) {
        const [{ items, marker = [], mark }] = paragraphs;
        if (!number) return [];
        const text = items.find(item => item.type === 'text') || {};
        if (!mark) {
            if (paragraphs.some(paragraph => paragraph.items.some(item => item.type === 'noteMark'))) return [];
            const end = items.findIndex(item => item.type !== 'text');
            const typed = (end === -1 ? items : items.slice(0, end)).map(item => item.text).join('').replace(/^[[(]/, '');
            const after = typed.slice(number.length);
            if (typed.startsWith(number) && !/^[\p{L}\p{N}]/u.test(after) && !after.startsWith(number[0])) return [];
        }
        const next = [...marker, ...items][0];
        return [{
            fontFamily: text.fontFamily, fontSize: text.fontSize || NOTE_TEXT_SIZE, ...mark,
            type: 'text', text: !next || next.type === 'tab' ? number : `${number} `, superscript: true
        }];
    }

    /**
     * Append a notes section: an empty line, the separator line, then each note's paragraphs.
     * The first starts with the note's number (see leadingNumber), and one that stands elsewhere in
     * the note is written there. Text keeps its run formatting, tabs
     * become <tab>, line breaks the body's newline, and a picture with data an <image> covering one
     * U+FFFC, as in body paragraphs; anything else a parsed item holds is skipped. Each paragraph
     * gets its own layout (alignment, indents, spacing and tab stops, see
     * DocxParser.noteParagraphLayout), written as a body paragraph's is. A note without parsed
     * paragraphs is its plain text, in a left-aligned paragraph without indents.
     * A list item's marker (see DocxParser.assignNoteMarkers) comes before its items, after the note's number.
     * @param {Array<{number: string, text: string, paragraphs: ?Array<{items: Array<Object>, layout: Object, marker?: Array<Object>}>}>} notes
     *   Footnotes or endnotes in reference order
     */
    appendNotesSection(notes) {
        // Empty line before separator (element references this newline)
        this.elements.push(`<paragraph Alignment="0" LeftIndent="0.0" RightIndent="0.0"><content startOffset="${this.currentOffset}" length="1" family="Times New Roman" size="12" /></paragraph>`);
        this.content += '\n';
        this.currentOffset += 1;

        // Separator line
        this.elements.push(`<paragraph Alignment="0" LeftIndent="0.0" RightIndent="0.0"><content startOffset="${this.currentOffset}" length="${NOTE_SEPARATOR.length}" family="Times New Roman" size="${NOTE_TEXT_SIZE}" /></paragraph>`);
        this.content += NOTE_SEPARATOR;
        this.currentOffset += NOTE_SEPARATOR.length;

        for (const note of notes) {
            const paragraphs = note.paragraphs && note.paragraphs.length > 0
                ? note.paragraphs
                : [{ items: [{ type: 'text', text: note.text, fontSize: NOTE_TEXT_SIZE }], layout: { alignment: 'left' } }];

            paragraphs.forEach(({ items: ownItems, layout: ownLayout, marker = [] }, index) => {
                const front = index === 0 ? this.leadingNumber({ ...note, paragraphs }) : [];
                const items = [...front, ...marker, ...ownItems.flatMap(item => {
                    if (item.type !== 'noteMark') return [item];
                    return note.number ? [{ ...item, type: 'text', text: note.number }] : [];
                })];
                const paraElements = [];
                const write = (text, element) => {
                    paraElements.push(element);
                    this.content += text;
                    this.currentOffset += text.length;
                };

                const layout = this.withRoomForStops(ownLayout, items);
                const stops = this.writtenTabStops(items, layout);
                for (const item of this.drawnRuns(items, layout, { stops })) {
                    if (item.type === 'text' && item.text) {
                        write(item.text, `<content startOffset="${this.currentOffset}" length="${item.text.length}" ${this.buildContentAttrs(item)} />`);
                    } else if (item.type === 'tab') {
                        write('\t', `<tab startOffset="${this.currentOffset}" length="1" ${this.fontAttrs(item)} />`);
                    } else if (item.type === 'break') {
                        write('\n', `<content startOffset="${this.currentOffset}" length="1" ${this.fontAttrs(item)} />`);
                    } else if (item.type === 'image' && item.data) {
                        write('\uFFFC', this.imageElement(item));
                    }
                }

                // A further paragraph with nothing in it, as an empty body paragraph is written
                if (paraElements.length === 0) {
                    write('\u200B', `<content startOffset="${this.currentOffset}" length="1" family="Times New Roman" size="${NOTE_TEXT_SIZE}" />`);
                }

                this.elements.push(this.buildParagraphElement(layout, paraElements, { stops }));
            });
        }
    }

    /**
     * Build paragraph element XML
     * @param {Object} paragraph - Paragraph data
     * @param {Array} childElements - Child element strings
     * @param {Object} line
     * @param {Array<Object>} line.stops - Its written tab stops (see writtenTabStops)
     * @param {number} [line.width] - The width of its lines, in points
     * @returns {string} Paragraph XML
     */
    buildParagraphElement(paragraph, childElements, { stops: usedStops, width = this.textWidth() }) {
        const alignmentMap = {
            'left': '0',
            'center': '1',
            'right': '2',
            'justify': '3'
        };
        const alignment = alignmentMap[paragraph.alignment] || '0';

        let attrs = `Alignment="${alignment}"`;

        // Indents and spacing in points, line spacing as the fraction over single spacing
        const decimal = value => (Number.isInteger(value) ? value.toFixed(1) : String(value));
        attrs += ` LeftIndent="${decimal(paragraph.leftIndent || 0)}"`;
        attrs += ` RightIndent="${decimal(paragraph.rightIndent || 0)}"`;
        if (paragraph.firstLineIndent) {
            attrs += ` FirstLineIndent="${decimal(paragraph.firstLineIndent)}"`;
        }

        if (paragraph.spaceBefore > 0) {
            attrs += ` SpaceAbove="${decimal(paragraph.spaceBefore)}"`;
        }
        if (paragraph.spaceAfter > 0) {
            attrs += ` SpaceBelow="${decimal(paragraph.spaceAfter)}"`;
        }
        const extraLineSpacing = Math.round(((paragraph.lineSpacing || 1) - 1) * 100) / 100;
        if (extraLineSpacing > 0) {
            attrs += ` LineSpacing="${decimal(extraLineSpacing)}"`;
        }

        // Tab stops as position:alignment:leader, positions in points from the left margin. The part of a
        // paragraph before or after a page break may hold no tab: it keeps the paragraph's own stops.
        const tabStops = childElements.some(element => element.startsWith('<tab '))
            ? usedStops : stopsBeforeEdge(paragraph.tabStops || [], width, paragraph.rightIndent || 0);
        if (tabStops.length > 0) {
            const stops = tabStops.map(stop => `${stop.position.toFixed(1)}:${stop.alignment}:${stop.leader}`);
            attrs += ` TabSet="${stops.join(',')}"`;
        }

        // Handle numbering/bullets
        if (paragraph.numbering) {
            attrs += this.buildListAttrs(paragraph.numbering);
        }

        return `<paragraph ${attrs}>${childElements.join('')}</paragraph>`;
    }

    /**
     * The tab stops a paragraph is written with. One that holds a tab also gets Word's default stops past its own
     * (see withDefaultTabStops), unless its stops are those of its positional tabs (see
     * DocxParser.placePositionalTabs), which Word aligns ignoring every other stop. The stops are then placed for the text
     * that stands at them (see decimalStopsAtEnd, stopsWithinEdge and stopsBeforeEdge).
     * @param {Array<Object>} items - Its parsed items, its marker's included
     * @param {Object} layout - Its indents and tab stops
     * @param {{width?: number}} [line] - The width of its lines, in points
     * @returns {Array<{position: number, alignment: number, leader: number}>} In position order
     */
    writtenTabStops(items, layout, { width = this.textWidth() } = {}) {
        const own = layout.tabStops || [];
        const rightIndent = layout.rightIndent || 0;
        let stops = own;
        if (items.some(({ type }) => type === 'tab')) {
            if (!layout.positionalTabStops) stops = this.withDefaultTabStops(own);
            if (own.some(({ alignment }) => alignment !== 0)) {
                const line = { start: this.lineStart(layout), left: layout.leftIndent || 0, right: width - rightIndent };
                stops = decimalStopsAtEnd(stops, own.length, tabUses(items, stops, line));
                stops = stopsWithinEdge(stops, tabUses(items, stops, line), width, rightIndent);
            }
        }
        return stopsBeforeEdge(stops, width, rightIndent);
    }

    /**
     * A paragraph without its right indent if it is one line whose last tab leads to a stop past that indent, as a line of
     * a table of contents does, or a header's: Word lets the text there end at the stop, and only longer lines wrap
     * at the indent. An editor that wraps at it would set the text on a line of its own.
     * @param {Object} layout - Its indents, alignment and tab stops
     * @param {Array<Object>} items - Its parsed items, its marker's included
     * @param {{width?: number}} [line] - The width of its lines, in points
     * @returns {Object} layout itself, or a copy with a rightIndent of 0
     */
    withRoomForStops(layout, items, { width = this.textWidth() } = {}) {
        const { rightIndent = 0, tabStops = [], leftIndent = 0 } = layout;
        const past = ({ position, alignment }) => alignment !== 0 && position > width - rightIndent + EDGE_STOP.past;
        if (!(rightIndent > 0) || !tabStops.some(past) || items.some(({ type }) => type === 'break' || type === 'pageBreak')) return layout;
        const stops = layout.positionalTabStops ? tabStops : this.withDefaultTabStops(tabStops);
        const uses = tabUses(items, stops, { start: this.lineStart(layout), left: leftIndent, right: width });
        if (uses.length === 0 || uses.some(({ sure }) => !sure)) return layout;
        const { first, before, width: following } = uses[uses.length - 1];
        return past(stops[first]) && before + following.most <= lastStopPosition(width, 0) ? { ...layout, rightIndent: 0 } : layout;
    }

    /**
     * Where a paragraph's text starts on its first line, in points: an automatic list marker stands before the left indent
     * @param {Object} layout - Its indents and numbering
     * @returns {number}
     */
    lineStart(layout) {
        return layout.numbering && !layout.numbering.asText ? layout.leftIndent || 0 : firstLineStart(layout);
    }

    /**
     * A paragraph's tab stops followed by the default stops Word puts past them: a left stop
     * without a leader at each multiple of the document's default tab interval (defaultTabStop),
     * measured from the left margin as the paragraph's own stops are, past its last stop and up to
     * the text width (see textWidth). Without them, the editor would place a tab past the last stop
     * by its own defaults instead of the document's, and a party block padded with tabs to Word's
     * default stops would lose its column. Positions are rounded to a tenth of a point,
     * as the paragraph's own are, each once. An interval under MIN_TAB_INTERVAL, which would fill
     * every paragraph with stops, is written at the multiples of it that are that far apart.
     * @param {Array<{position: number, alignment: number, leader: number}>} stops -
     *   The paragraph's own stops, in position order
     * @returns {Array<{position: number, alignment: number, leader: number}>} In position order
     */
    withDefaultTabStops(stops) {
        const interval = this.defaultTabStop * Math.max(1, Math.ceil(MIN_TAB_INTERVAL / this.defaultTabStop));
        const limit = Math.round(this.textWidth() * 10);
        const lastStop = stops[stops.length - 1];
        // In tenths of a point: the position a default stop must lie past, then the last one written
        let past = lastStop ? Math.round(lastStop.position * 10) : 0;
        const result = [...stops];
        // From the first multiple that can lie past it
        for (let k = Math.max(1, Math.floor(past / 10 / interval)); ; k++) {
            const tenths = Math.round(k * interval * 10);
            if (tenths > limit) break;
            if (tenths <= past) continue;
            result.push({ position: tenths / 10, alignment: 0, leader: 0 });
            past = tenths;
        }
        return result;
    }

    /**
     * The width the text runs across on the written page: A4, in the orientation the <pageFormat>
     * gives, less its left and right margins as written (see generatePageFormat)
     * @returns {number} Points
     */
    textWidth() {
        return writtenTextWidth(this.pageSetup);
    }

    /**
     * Build the list attributes of a list paragraph. A bullet level gets the documented BulletType
     * that draws its bullet character (see bulletType), or BULLET_TYPE_ELLIPSE when none does; a
     * numbered level the NumberType that draws its marker (see listNumberType). A level with no
     * definition (its abstract numbering, list style link or level is missing, or numbering.xml
     * couldn't be read; the parser reports these as listMarkers) is numbered 1., 2., as LibreOffice
     * draws it. The ListId is the paragraph's list group (listId, see DocxParser.assignListGroups), or its numId
     * when the parser gives none.
     * @param {Object} numbering - Paragraph numbering (level, numId, listId and, if numbering.xml
     *   defines it, format, lvlText, bullet and picture; asText when its marker is written as text
     *   or it shows none)
     * @returns {string} Attributes string, with a leading space, or '' if the paragraph isn't written as a list item
     */
    buildListAttrs(numbering) {
        const { level, numId, format } = numbering;
        if (numbering.asText || format === 'none') return '';
        const list = ` ListLevel="${level}" ListId="${escapeXml(numbering.listId ?? numId)}"`;
        if (format === 'bullet') {
            const type = (!numbering.picture && bulletType(numbering.bullet)) || 'BULLET_TYPE_ELLIPSE';
            return ` Bulleted="true" BulletType="${type}"${list}`;
        }
        // A number format that isn't known is written as decimal, with its own "." or ")" after it
        const type = listNumberType(numbering) || listNumberType({ ...numbering, format: 'decimal' });
        return ` Numbered="true" NumberType="${type || 'NUMBER_TYPE_NUMBER_DOT'}"${list}`;
    }

    /**
     * The family and size attributes of a line break or an empty paragraph's placeholder, which
     * draw nothing but set the line's height: those of its run or paragraph mark, else Times New
     * Roman 12 (for a parsed object without them)
     * @param {?{fontFamily: ?string, fontSize: ?number}} font - A break item or a paragraph's markRun
     * @returns {string} Attributes string
     */
    fontAttrs(font) {
        return `family="${escapeXml((font && font.fontFamily) || 'Times New Roman')}" size="${(font && font.fontSize) || 12}"`;
    }

    /**
     * A paragraph's items with the line of its underlined, struck or highlighted tabs drawn: fill-in
     * and signature lines are made of such tabs, and a <tab> has only a font and size (Docs.md). Spaces in
     * the tab's formatting go before it, as many as surely fit in front of its stop, and the
     * tab stays, so what follows it keeps its column. Tabs in a row with the same formatting are one
     * line: one run of spaces past the stops of all but the last, then one tab to the last one's.
     * The text before a tab is only estimated (see editorWidth), so the line may start at one of several
     * places. With text after it on its line, the spaces have to lead to the right stop from all of
     * them (see lineSpaces): where none do, the tab stays without spaces. With nothing after it the
     * line matters more than where it ends, and it is drawn to the farthest of the stops it may reach.
     * Text at a centered, right or decimal stop would be aligned together with spaces after it, and so
     * move: the tab after it gets none, or few if it is all of a line that ends there. Without such text,
     * the spaces of a row of tabs would be aligned themselves: its first tab gets none.
     * @param {Array<Object>} items - Parsed items (see DocxParser.parseRun)
     * @param {Object} layout - The paragraph's indents and tab stops, as buildParagraphElement reads them
     * @param {Object} line
     * @param {Array<Object>} line.stops - Its written tab stops (see writtenTabStops)
     * @param {number} [line.width] - The width of its lines, in points
     * @returns {Array<Object>}
     */
    drawnRuns(items, layout, { stops, width = this.textWidth() }) {
        if (!items.some(isDrawnTab)) return items;
        const left = layout.leftIndent || 0;
        const right = width - (layout.rightIndent || 0);
        const start = this.lineStart(layout);
        // How far the line reaches: the ranges it may end in, in order, or null once the text may wrap
        let places = [{ least: start, most: start }];
        // Whether the last tab may lead to a stop that isn't a left one, and whether there is text since it
        let aligned = false;
        let held = false;
        const drawn = [];
        const following = widthsToNextTab(items);
        const { labelled, followed } = lineNeighbors(items);
        for (let i = 0; i < items.length; i++) {
            const item = items[i];
            if (item.type === 'break' || item.type === 'pageBreak') {
                places = [{ least: left, most: left }];
                aligned = held = false;
            } else if (item.type !== 'tab') {
                const width = editorWidth(item);
                places = places && places.map(place => ({ ...place, least: place.least + width.least, most: place.most + width.most }));
                if (places && places.some(({ most }) => most > right)) places = null;
            } else {
                if (places && held) places = places.map(place => place.textEnd ? { least: place.textEnd, most: place.textEnd } : place);
                places = places && splitAtStops(places, stops);
                // Without a stop left for it, where the tab leads isn't known
                const past = places ? places.filter(({ least }) => !stops.some(({ position }) => position > least)).length : 0;
                // It may still lead to the last one, which spaces would pass
                const unclear = past > 0 && past < places.length && followed[i];
                if (past > 0) places = null;
                let line = null;
                if (isDrawnTab(item)) {
                    if (places && !followed[i]) places = places.slice(-1);
                    let count = 1;
                    while (count < stops.length && i + count < items.length && isSameLine(item, items[i + count])) count++;
                    // After such a stop only a single tab can be drawn, whose spaces don't pass the next one
                    const alone = count === 1;
                    for (; places && (!aligned || alone && !held) && !line && count > 0; count--) {
                        line = lineSpaces(item, { places, stops, count, right, following: following[i + count - 1], followed: followed[i] });
                    }
                    // Nowhere to measure to, or hardly any room at the end of a line: a short line rather than none
                    const short = aligned ? alone && !followed[i] : !followed[i] || !places && !labelled[i] && !unclear;
                    if (!line && short) {
                        const { space } = fontWidths(item);
                        const size = item.fontSize || 12;
                        const spaces = Math.ceil(SHORT_FILL_LINE / (space * size));
                        drawn.push({ ...item, type: 'text', text: ' '.repeat(spaces) });
                        const widths = [space * size, Math.round(space * size)];
                        places = places && places.map(({ least, most }) => ({ least: least + spaces * Math.min(...widths), most: most + spaces * Math.max(...widths) }));
                    }
                }
                if (line) {
                    drawn.push({ ...item, type: 'text', text: ' '.repeat(line.spaces) });
                    places = line.places;
                    i += line.count - 1;
                } else if (places) {
                    places = placesAfterTab(places, stops, right, following[i]);
                }
                aligned = !!places && places.some(place => place.aligned);
                held = aligned && following[i] > 0;
            }
            drawn.push(items[i]);
        }
        return drawn;
    }

    /**
     * Build content element attributes. Automatic-color text (no run color) on a dark background
     * is written white, as Word shows it: the background is the run's own (highlighting or
     * shading), else the one it sits on (see isDarkColor). Text whose own color can't be read on
     * what is written behind it, but can on the paragraph shading or text box fill Word draws there
     * (run.backdrop), gets that color as its background; where that fill isn't known, it is
     * written without its color.
     * @param {Object} run - Run data
     * @param {?string} [backdrop] - The fill the run is drawn on when it has no background of its
     *   own: its table cell's written fill, '#RRGGBB'
     * @returns {string} Attributes string
     */
    buildContentAttrs(run, backdrop = null) {
        const attrs = [];
        run = readableRun(run, backdrop);

        attrs.push(`family="${escapeXml(run.fontFamily || 'Times New Roman')}"`);
        attrs.push(`size="${run.fontSize || 12}"`);

        if (run.bold) attrs.push('bold="true"');
        if (run.italic) attrs.push('italic="true"');
        if (run.underline) attrs.push('underline="true"');
        if (run.strike) attrs.push('strikethrough="true"');
        // Superscript (w:vertAlign), as note marks are written; the size stays the run's own
        if (run.superscript) attrs.push('superscript="true"');

        if (run.color) {
            // Convert hex color to RGB integer
            const rgb = this.hexToRgbInt(run.color);
            attrs.push(`foreground="${rgb}"`);
        } else if (isDarkColor(run.background || backdrop)) {
            attrs.push(`foreground="${this.hexToRgbInt('#FFFFFF')}"`);
        }

        // Highlighting or run shading, the documented content background color
        if (run.background) attrs.push(`background="${this.hexToRgbInt(run.background)}"`);

        return attrs.join(' ');
    }

    /**
     * Process a table of the document itself
     * @param {Object} table - Parsed table
     */
    processTable(table) {
        this.elements.push(this.tableElement(table));
    }

    /**
     * The <table> element of a parsed table, its cells' text added to the content in reading
     * order. A table nested in a cell is written the same way, in its place in the cell.
     * @param {Object} table - Parsed table
     * @param {?string} [backdrop] - The fill of the cell a nested table sits in, which shows
     *   through its cells that have no fill of their own
     * @param {number} [space] - The width it can take, in points: the text's, or that of the cell it is in
     * @returns {string} The element
     */
    tableElement(table, backdrop = null, space = this.textWidth()) {
        const widths = this.writtenColumnWidths(table, space);

        const merges = verticalMerges(table);
        // The edges each cell draws; the cells of a vertical merge are joined by dropping the edges between them
        const specs = table.rows.map((row, i) => row.cells.map((cell, j) => {
            const merge = merges[i][j];
            return this.cellEdges(cell, table)
                & ~(merge.joinsAbove ? BORDER_TOP : 0)
                & ~(merge.joinsBelow ? BORDER_BOTTOM : 0);
        }));
        const border = specs.some(row => row.some(spec => spec !== 0)) ? 'borderCell' : 'borderNone';
        // The grid columns a row leaves out before or after its cells (w:gridBefore, w:gridAfter)
        // keep their place with one empty cell, where Word draws no cell. It adds nothing to the content.
        const gap = (span, size) => {
            let attrs = span > 1 ? ` colspan="${span}"` : '';
            if (border === 'borderCell') attrs += ' border="borderNone"';
            return `<cell${attrs}>${this.emptyCellContent(size)}</cell>`;
        };
        const rowElements = [];

        for (let i = 0; i < table.rows.length; i++) {
            const row = table.rows[i];
            const cellElements = [];
            // An empty cell is no taller than the row's smallest text, so it doesn't raise the row
            const sizes = row.cells.filter((cell, j) => !merges[i][j].joinsAbove).map(smallestTextSize).filter(Boolean);
            const smallest = sizes.reduce((min, size) => Math.min(min, size), Infinity);
            const emptySize = cell => {
                const size = Math.min(smallest, (cell && smallestTextSize(cell)) || Infinity);
                return Number.isFinite(size) ? size : undefined;
            };
            if (row.gridBefore > 0) cellElements.push(gap(row.gridBefore, emptySize()));
            // Each cell's width: that of the columns it spans
            let column = row.gridBefore || 0;
            const cellWidths = row.cells.map(cell => widths.slice(column, column += Math.max(1, cell.colspan || 1))
                .reduce((sum, width) => sum + width, 0));
            const extra = this.rowSpace(row, merges[i], cellWidths);

            for (let j = 0; j < row.cells.length; j++) {
                const cell = row.cells[j];
                const merge = merges[i][j];
                // A merged area is shaded the way its first cell is
                const fill = merge.first.bgColor;

                // A continued vertical merge keeps its grid column with an empty cell,
                // since the format has no rowspan. It adds nothing to the content.
                const cellContent = merge.joinsAbove
                    ? this.emptyCellContent(emptySize(cell))
                    : this.processTableCell(cell, fill || backdrop, cellWidths[j], extra && extra.cell === cell ? extra : null);

                let cellAttrs = '';
                if (cell.colspan > 1) {
                    cellAttrs += ` colspan="${cell.colspan}"`;
                }
                if (fill) {
                    cellAttrs += ` fillColor="${this.hexToRgbInt(fill)}"`;
                }
                const align = VERTICAL_ALIGN.get(cell.vAlign);
                if (align) {
                    cellAttrs += ` align="${align}"`;
                }
                // A cell with all four edges takes the table's border; one with none has no border
                const spec = specs[i][j];
                if (border === 'borderCell' && spec === 0) {
                    cellAttrs += ' border="borderNone"';
                } else if (border === 'borderCell' && spec !== BORDER_ALL) {
                    cellAttrs += ` borderSpec="${spec}"`;
                }
                // The heaviest line the cell draws, unless it is Word's default line
                if (border === 'borderCell' && spec !== 0) {
                    const { line } = cellBorderChoice(cell, merge);
                    if (line && !isDefaultBorderLine(line)) {
                        const { borderStyle, borderWidth, borderColor } = cellBorderLine(line);
                        cellAttrs += ` borderStyle="${borderStyle}" borderWidth="${borderWidth}" borderColor="${borderColor}"`;
                    }
                }

                cellElements.push(`<cell${cellAttrs}>${cellContent}</cell>`);
            }
            if (row.gridAfter > 0) cellElements.push(gap(row.gridAfter, emptySize()));

            // A row Word repeats at the top of each page is Docs.md's header row ("Satır": rowType)
            const rowType = row.header ? 'headerRow' : 'dataRow';
            rowElements.push(`<row rowName="row${i + 1}" rowType="${rowType}">${cellElements.join('')}</row>`);
        }

        return `<table tableName="Table" columnCount="${widths.length}" columnSpans="${widths.join(',')}" border="${border}">${rowElements.join('')}</table>`;
    }

    /**
     * The widths a table's columns are written with (columnSpans), in whole points, which is what
     * Docs.md gives them in; an editor that takes them as shares reads the same proportions. A table
     * wider than its room is scaled to it, and no column is written with less than a point. A column
     * without a width takes an average one, and a table without any is as wide as its room.
     * @param {Object} table - Parsed table
     * @param {number} space - The width it can take, in points
     * @returns {number[]} One per column: as many as columnWidths has, or as the widest row needs
     */
    writtenColumnWidths(table, space) {
        const count = table.rows.reduce((most, row) => Math.max(most, (row.gridBefore || 0) + (row.gridAfter || 0) +
            row.cells.reduce((sum, cell) => sum + Math.max(1, cell.colspan || 1), 0)), Math.max(1, table.columnWidths.length));
        const usable = width => width > 0 && Number.isFinite(width);
        const given = table.columnWidths.filter(usable);
        const average = given.length > 0 ? given.reduce((sum, width) => sum + width, 0) / given.length : space / count;
        const widths = Array.from({ length: count }, (_, c) => (usable(table.columnWidths[c]) ? table.columnWidths[c] : average));
        const total = widths.reduce((sum, width) => sum + width, 0);
        const scale = total > space ? space / total : 1;
        return widths.map(width => Math.max(1, Math.round(width * scale)));
    }

    /**
     * The empty space a row's height leaves around its text, and the cell it is written in. Docs.md
     * names <row height>, but not whether the editor takes it as an exact height, which would cut off
     * text added to the row, so the height is kept as space above and below a cell's text. The
     * text is measured generously (see estimatedCellHeight), and a row it may fill gets none.
     * An empty cell takes the space if there is one, else the cell with the most text; one that isn't
     * merged with the row below goes first. The space goes under the text, above it, or both, by the
     * cell's vertical alignment.
     * @param {Object} row - Parsed row; height is its height in points, if it has one
     * @param {Array<{joinsAbove: boolean, joinsBelow: boolean}>} merges - Its cells' vertical merges
     * @param {number[]} widths - Its cells' widths in points
     * @returns {{cell: Object, above: number, below: number}|null}
     */
    rowSpace(row, merges, widths) {
        if (!(row.height > 0)) return null;
        const cells = row.cells.map((cell, j) => ({ cell, merge: merges[j], height: merges[j].joinsAbove ? 0 : this.estimatedCellHeight(cell, widths[j]) }));
        if (!cells.every(({ height }) => row.height - height >= MIN_ROW_SPACE)) return null;
        const rank = ({ cell, merge }) => (merge.joinsBelow ? 0 : 2) + (cellIsBlank(cell) ? 1 : 0);
        const [best] = cells.filter(({ cell, merge }) => !merge.joinsAbove && (cell.blocks || cell.paragraphs).length > 0)
            .sort((a, b) => rank(b) - rank(a) || b.height - a.height);
        if (!best) return null;
        const space = Math.floor((row.height - best.height) * 10) / 10;
        const above = { center: Math.floor(space * 5) / 10, bottom: space }[best.cell.vAlign] || 0;
        return { cell: best.cell, above, below: Math.round((space - above) * 10) / 10 };
    }

    /**
     * About how tall a cell's content is, in points, rather more than less
     * @param {Object} cell - Parsed cell
     * @param {number} width - The cell's width in points
     * @returns {number} Infinity for a cell with a nested table, which isn't measured
     */
    estimatedCellHeight(cell, width) {
        return (cell.blocks || cell.paragraphs).reduce((sum, block) => sum +
            (block.type === 'table' ? Infinity : estimatedTextHeight(block, width - CELL_SIDE_MARGINS)), 0);
    }

    /**
     * The <cell borderSpec> bits of the edges a parsed cell draws. A cell without parsed
     * edges draws all four, unless its table has no border.
     * @param {Object} cell - Parsed cell
     * @param {Object} table - Its parsed table
     * @returns {number} Edge bits (0 to 15)
     */
    cellEdges(cell, table) {
        const edges = cell.borders;
        if (!edges) return table.border === 'borderNone' ? 0 : BORDER_ALL;
        return (edges.top ? BORDER_TOP : 0) | (edges.right ? BORDER_RIGHT : 0) |
            (edges.bottom ? BORDER_BOTTOM : 0) | (edges.left ? BORDER_LEFT : 0);
    }

    /**
     * The <image> element of a picture, at the current offset
     * @param {{data: string, width: number, height: number}} image - A parsed picture
     * @returns {string}
     * @throws {Error} With code 'tooLarge' when the pictures alone pass maxXmlLength
     */
    imageElement({ data, width, height }) {
        this.imageLength += data.length;
        if (this.imageLength > this.maxXmlLength) throw outputTooLarge();
        return `<image startOffset="${this.currentOffset}" length="1" imageData="${data}" width="${width}" height="${height}" />`;
    }

    /**
     * Content of a cell that holds no text: one paragraph covering no characters
     * @param {number} [size] - Its font size, which sets the height of its line
     * @returns {string} Cell content elements
     */
    emptyCellContent(size = 12) {
        return `<paragraph Alignment="0" LeftIndent="0.0" RightIndent="0.0"><content startOffset="${this.currentOffset}" length="0" family="Times New Roman" size="${size}" /></paragraph>`;
    }

    /**
     * Process a table cell: its paragraphs, and the tables nested in it, in document order
     * @param {Object} cell - Parsed cell: its blocks (paragraphs and tables), else its paragraphs
     * @param {?string} [backdrop] - The fill its text is drawn on: its own, else that of the cell
     *   its table is nested in
     * @param {number} [width] - The cell's width in points, the room of its lines and of a table nested in it
     * @param {?{above: number, below: number}} [extra] - Space to add above and below its text (see rowSpace)
     * @returns {string} Cell content elements
     */
    processTableCell(cell, backdrop = null, width = this.textWidth(), extra = null) {
        const cellElements = [];
        const blocks = [...(cell.blocks || cell.paragraphs)];
        if (extra) {
            const last = blocks.length - 1;
            const add = (space, more) => Math.round(((space || 0) + more) * 10) / 10;
            blocks[0] = { ...blocks[0], spaceBefore: add(blocks[0].spaceBefore, extra.above) };
            blocks[last] = { ...blocks[last], spaceAfter: add(blocks[last].spaceAfter, extra.below) };
        }

        for (let i = 0; i < blocks.length; i++) {
            // A nested table's cells add their own text; no line break follows the table
            if (blocks[i].type === 'table') {
                cellElements.push(this.tableElement(blocks[i], backdrop, Math.max(1, width - CELL_SIDE_MARGINS)));
                continue;
            }

            const paraElements = [];
            const room = width - CELL_SIDE_MARGINS;
            let runs = this.runsWithMarker(blocks[i], true);
            const paragraph = this.withRoomForStops(blocks[i], runs, { width: room });
            let stops = this.writtenTabStops(runs, paragraph, { width: room });
            // Never both: a list item isn't lined up at a decimal stop
            if (alignsAtDecimalStop(paragraph, width)) {
                const { fontFamily, fontSize } = paragraph.runs.find(run => run.type === 'text') || {};
                const lined = [{ type: 'tab', fontFamily, fontSize }, ...paragraph.runs];
                const linedStops = this.writtenTabStops(lined, paragraph, { width: room });
                if (fitsAtDecimalStop(paragraph.runs, linedStops[0], room - (paragraph.rightIndent || 0))) [runs, stops] = [lined, linedStops];
            }

            for (const run of this.drawnRuns(runs, paragraph, { stops, width: room })) {
                if (run.type === 'text') {
                    const text = run.text;
                    const attrs = this.buildContentAttrs(run, backdrop);
                    paraElements.push(`<content startOffset="${this.currentOffset}" length="${text.length}" ${attrs} />`);
                    this.content += text;
                    this.currentOffset += text.length;
                } else if (run.type === 'tab') {
                    paraElements.push(`<tab startOffset="${this.currentOffset}" length="1" ${this.fontAttrs(run)} />`);
                    this.content += '\t';
                    this.currentOffset += 1;
                } else if (run.type === 'break' || run.type === 'pageBreak') {
                    // A page break can't split a cell, so treat it as a line break, in its run's font and size
                    paraElements.push(`<content startOffset="${this.currentOffset}" length="1" ${this.fontAttrs(run)} />`);
                    this.content += '\n';
                    this.currentOffset += 1;
                } else if (run.type === 'image' && run.data) {
                    paraElements.push(this.imageElement(run));
                    this.content += '\uFFFC';
                    this.currentOffset += 1;
                } else if (run.type === 'footnoteRef' || run.type === 'endnoteRef') {
                    const mark = this.collectNote(run);
                    if (mark) {
                        paraElements.push(`<content startOffset="${this.currentOffset}" length="${mark.length}" ${this.buildContentAttrs(run, backdrop)} />`);
                        this.content += mark;
                        this.currentOffset += mark.length;
                    }
                }
            }

            // Empty paragraph: still written, as every paragraph of a cell is (see paragraphIsWritten)
            if (paraElements.length === 0) {
                this.content += ' ';
                paraElements.push(`<content startOffset="${this.currentOffset}" length="1" ${this.fontAttrs(paragraph.markRun)} />`);
                this.currentOffset += 1;
            }

            cellElements.push(this.buildParagraphElement(paragraph, paraElements, { stops, width: room }));

            // Add newline between paragraphs, and before a nested table (except last)
            if (i < blocks.length - 1) {
                this.content += '\n';
                this.currentOffset += 1;
            }
        }

        // Empty cell
        if (cellElements.length === 0) {
            this.content += ' ';
            cellElements.push(`<paragraph Alignment="0" LeftIndent="0.0" RightIndent="0.0"><content startOffset="${this.currentOffset}" length="1" family="Times New Roman" size="12" /></paragraph>`);
            this.currentOffset += 1;
        }

        return cellElements.join('');
    }

    /**
     * The <pageFormat> element from the parsed page setup. mediaSizeName stays 1 (A4),
     * the only paper size the UDF format documents.
     * @returns {string} The element
     */
    generatePageFormat() {
        const setup = this.pageSetup;
        const points = value => Number.isFinite(value) && value >= 0
            ? (Number.isInteger(value) ? value.toFixed(1) : String(value))
            : null;
        const attributes = {
            leftMargin: points(setup.leftMargin),
            rightMargin: points(setup.rightMargin),
            topMargin: points(setup.topMargin),
            bottomMargin: points(setup.bottomMargin),
            // 0 is landscape, 1 portrait
            paperOrientation: typeof setup.landscape === 'boolean' ? (setup.landscape ? '0' : '1') : null,
            headerFOffset: points(setup.headerOffset),
            footerFOffset: points(setup.footerOffset)
        };

        const values = Object.entries(DEFAULT_PAGE_FORMAT)
            .map(([name, fallback]) => `${name}="${attributes[name] ?? fallback}"`)
            .join(' ');
        return `<pageFormat mediaSizeName="1" ${values} />`;
    }

    /**
     * The page's background picture, which the editor draws behind the text of every page
     * @param {{data: string, left: number, top: number, right: number, bottom: number}|null} background -
     *   See DocxParser.finishBackground
     * @returns {string} The <bgImage>, or '' without one
     */
    generateBackground(background) {
        if (!background || !background.data) return '';
        const { width, height } = this.pageSetup.landscape ? { width: A4_POINTS[1], height: A4_POINTS[0] } : { width: A4_POINTS[0], height: A4_POINTS[1] };
        const points = value => (Math.round(value * 100) / 100).toFixed(1 + (Math.round(value * 100) % 10 !== 0));
        // "Rigt" is the format's own spelling
        return `<bgImage bgImageSource="" bgImageData="${background.data}" bgImageBottomMargin="${points(background.bottom * height)}" ` +
            `bgImageUpMargin="${points(background.top * height)}" bgImageRigtMargin="${points(background.right * width)}" ` +
            `bgImageLeftMargin="${points(background.left * width)}" />`;
    }

    /**
     * Generate final UDF XML
     * @returns {string} Complete XML content
     */
    generateXml() {
        const length = this.elements.reduce((sum, element) => sum + element.length + 1, this.content.length + this.background.length);
        // The rest of the document takes under a thousandth of this
        if (length > this.maxXmlLength - Math.min(10000, this.maxXmlLength / 1000)) throw outputTooLarge();
        const template = `<?xml version="1.0" encoding="UTF-8" ?>
<template format_id="1.8">
<content>${cdata(this.content)}</content>
<properties>${this.generatePageFormat()}${this.background}</properties>
<elements resolver="hvl-default">
${this.elements.join('\n')}
</elements>
<styles><style name="default" description="Geçerli" family="Dialog" size="12" bold="false" italic="false" foreground="-13421773" FONT_ATTRIBUTE_KEY="javax.swing.plaf.FontUIResource[family=Dialog,name=Dialog,style=plain,size=12]" /><style name="hvl-default" family="Times New Roman" size="12" description="Gövde" /></styles>
</template>`;

        return template;
    }

    /**
     * Convert hex color to RGB integer (Java-style signed int)
     * @param {string} hex - Hex color (e.g., "#FF0000")
     * @returns {number} RGB integer
     */
    hexToRgbInt(hex) {
        return hexToRgbInt(hex); // The shared helper in utils.js
    }
}
