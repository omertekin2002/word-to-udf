/**
 * PDF Reader Module
 * Reads what each page of a PDF draws, through pdf.js (vendored in js/vendor/pdfjs): its letters
 * with their positions, fonts and colors, and its ruled lines, fills, pictures and drawings.
 * js/pdf-parser.js rebuilds the document's paragraphs and tables from that.
 *
 * pdf.js is loaded the first time a PDF is converted, from this site, and runs on the page itself
 * rather than in a worker: the page's Content-Security-Policy, which blocks every connection,
 * then covers it too (a worker started from its own file would have no policy).
 */

// Where the vendored pdf.js is, relative to the page, and its decoders for scanned pages
// (JBIG2, CCITT fax and JPEG 2000), which it loads from there when a picture needs one
const PDF_DECODERS_FOLDER = 'js/vendor/pdfjs/wasm/';

// A line is at most this thick, in points; anything thicker is a filled area
const MAX_RULE_THICKNESS = 3;
// A stroke this wide is a band of color, as a highlighter pen leaves
const MIN_BAND_THICKNESS = 6;
// The least opacity text is written with: paler, it couldn't be read
const MIN_TEXT_OPACITY = 0.15;
// The shortest side of a picture or drawing worth keeping, in points
const MIN_PICTURE_SIDE = 4;
// How far a line may stray from horizontal or vertical, in points
const RULE_SLANT = 0.6;

// Painted at this opacity or more, something hides what is under it
const OPAQUE = 0.85;
// The longest side of a check box, in points
const MAX_CHECK_BOX = 21;

// The most a page's text may slant and still be turned back level, in degrees
const MAX_PAGE_SKEW = 10;
// Turned text this close to the page's edge, as a share of the page, is a note along it; and how close
// text in small letters is, which can run in several lines
const EDGE_NOTE = 0.1;
const SMALL_EDGE_NOTE = 0.15;
const SMALL_NOTE_SIZE = 10;

// Resolution limits of the pictures written: dots per inch, and pixels on the longer side
const PICTURE_MAX_DPI = 300;
const PICTURE_MIN_DPI = 96;
const PICTURE_MAX_PIXELS = 1500;
// A whole page written as a picture (a scan, or text that can't be read), at the size it is shown
// at: readable when printed, at a few hundred kilobytes a page
const PAGE_PICTURE_DPI = 150;
const PICTURE_JPEG_QUALITY = 0.85;
// A PNG is kept unless a JPEG is smaller than this share of it: line art stays sharp as PNG
const PNG_PREFERENCE = 0.8;

// What pdf.js says, and only in the console, when it passes over a damaged part of a page and goes
// on without it: data that can't be unpacked, operators cut short or that don't exist, a form that
// isn't in the file. What it says of fonts, colors and pictures isn't among these.
const PAGE_DAMAGE = new RegExp('^(?:Info: Bad encoding in flate stream|Warning: (?:Invalid stream:|Filter ".*" is not supported|' +
    'Unterminated (?:hex )?string|getHexString - ignoring|Unknown command|Skipping command|findDefaultInlineStreamEnd|' +
    'getContentStream - ignoring|getOperatorList - ignoring (?:errors|operator|annotation data)))');
// The same for something drawn from elsewhere in the file: a form, or a picture (see PdfPageInterpreter.absent)
const ABSENT_OBJECT = /^Warning: getOperatorList - ignoring XObject/;
// What it says when the last page isn't where the page tree has it, with the pages the tree counts
const WRONG_PAGE_COUNT = /^Warning: checkLastPage - invalid \/Pages tree \/Count: (\d+)/;

// Annotation types that are remarks on the document rather than part of it
const REMARK_ANNOTATIONS = ['Text', 'Popup', 'Highlight', 'Underline', 'Squiggly', 'StrikeOut', 'Caret'];
// Those that only show an icon where the remark is, and those that mark the text itself
const ICON_ANNOTATIONS = ['Text', 'Popup', 'Caret'];
const MARKUP_ANNOTATIONS = ['Highlight', 'Underline', 'Squiggly', 'StrikeOut'];
// Those that are lines and shapes, which pdf.js draws itself where the file doesn't say how they look
const DRAWN_ANNOTATIONS = ['Ink', 'Line', 'PolyLine', 'Polygon', 'Square', 'Circle'];
// Annotation flags that keep one off the page (PDF 32000-1, 12.5.3, bits 2 and 6)
const ANNOTATION_HIDDEN_FLAGS = 2 | 32;
// The annotation flag that lets an annotation print (PDF 32000-1, 12.5.3, bit 3)
const ANNOTATION_PRINT_FLAG = 4;

// Font names, as PDF producers write them without spaces and styles, by the family the UYAP
// editor's computer is likely to have: metric-compatible substitutes map to the font they stand for
const PDF_FONT_FAMILIES = [
    [/^(timesnewroman|times|liberationserif|tinos|nimbusrom|termes|freeserif)/, 'Times New Roman'],
    [/^(arialnarrow|liberationsansnarrow)/, 'Arial Narrow'],
    [/^(arial|helvetica|liberationsans|arimo|nimbussan|freesans|heros)/, 'Arial'],
    [/^(couriernew|courier|liberationmono|cousine|nimbusmon|freemono)/, 'Courier New'],
    [/^(calibri|carlito)/, 'Calibri'],
    [/^(cambria|caladea)/, 'Cambria'],
    [/^verdana/, 'Verdana'],
    [/^tahoma/, 'Tahoma'],
    [/^georgia/, 'Georgia'],
    [/^garamond/, 'Garamond'],
    [/^(bookantiqua|palatino)/, 'Book Antiqua'],
    [/^bookmanoldstyle/, 'Bookman Old Style'],
    [/^centurygothic/, 'Century Gothic'],
    [/^comicsans/, 'Comic Sans MS'],
    [/^trebuchet/, 'Trebuchet MS'],
    [/^segoeui/, 'Segoe UI'],
    [/^consolas/, 'Consolas'],
    [/^candara/, 'Candara'],
    [/^constantia/, 'Constantia'],
    [/^corbel/, 'Corbel'],
    [/^aptos/, 'Aptos']
];
// TeX's own fonts, which no other program has: Computer Modern and its successors, by what the
// letters after the prefix stand for
const TEX_FONTS = [
    [/^(?:(?:cm|sf)tt|lmmono)/, 'Courier New'],
    [/^(?:(?:cm|sf)ss|lmsans)/, 'Arial'],
    [/^(?:cm|sf)(?:r|rm|b|bx|bxti|bxsl|ti|sl|csc|cc|mi|mib|sy|bsy|ex)\d+$|^lm(?:roman|math)/, 'Times New Roman']
];
// Names a producer makes up when it doesn't keep the font's own (CIDFont+F1, F12, TT0, T3_1, TTE1A2B3C0t00...)
const ANONYMOUS_FONT = /^(?:(?:cid)?font\+?)?(?:f|tt|t3[_-]|t1[_-]|c\d[_-]|r)?\d+$|^tte[0-9a-f]+t\d+$|^cidfont|^type3|^unknown|^g_d\d/i;
// Fonts whose letters are drawings: symbols this converter has no table for, and icons
const OTHER_SYMBOL_FONTS = /^webdings|^wingdings3|^marlett|^mtextra|fontawesome|glyphicon|icomoon|flaticon/;
// "Icons" as a word of a font's name, as in MaterialIcons-Regular; Lexicon and Rubicon are text fonts
const ICON_FONT = /(?:^|[\s_-])[Ii]cons?(?![a-z])|[a-z\d]Icons?(?![a-z])/;
// Fonts that draw barcodes
const BARCODE_FONT = /barcode|idautomation|code(?:39|93|128)|c(?:39|128)(?:hr|tt)|3of9|ean(?:8|13)$|^upca/;
// Parts of font names whose small and capital letters belong to one word
const FONT_NAME_WORDS = /DejaVu|OpenSymbol|StarSymbol|CJK|[A-ZÇĞİÖŞÜ]{2,}(?=[A-ZÇĞİÖŞÜ][a-zçğıöşü])|[A-ZÇĞİÖŞÜ]?[^A-ZÇĞİÖŞÜ]+|[A-ZÇĞİÖŞÜ]+/g;

// ZapfDingbats' codes, which its marks are drawn by (Adobe's own encoding of it): U+2701 to U+27BE
// in order, but for the marks Unicode already had elsewhere
const ZAPF_DINGBATS = {
    0x25: '\u260E', 0x2A: '\u261B', 0x2B: '\u261E', 0x48: '\u2605', 0x6C: '\u25CF', 0x6E: '\u25A0', 0x73: '\u25B2', 0x74: '\u25BC',
    0x75: '\u25C6', 0x77: '\u25D7', 0xA8: '\u2663', 0xA9: '\u2666', 0xAA: '\u2665', 0xAB: '\u2660', 0xD5: '\u2192', 0xD6: '\u2194', 0xD7: '\u2195'
};
for (let code = 0x21; code <= 0xFE; code++) {
    if (ZAPF_DINGBATS[code] || (code > 0x8D && code < 0xA1) || code === 0x7F || code === 0xF0) continue;
    if (code >= 0xAC && code <= 0xB5) ZAPF_DINGBATS[code] = String.fromCharCode(0x2460 + code - 0xAC);
    else if (code >= 0x80 && code <= 0x8D) ZAPF_DINGBATS[code] = String.fromCharCode(0x2768 + code - 0x80);
    else ZAPF_DINGBATS[code] = String.fromCharCode((code < 0x80 ? 0x26E0 : 0x26C0) + code);
}

// LibreOffice draws the marks of Symbol, Wingdings and Wingdings 2 with a font of its own where they
// aren't installed, and keeps their codes in the PDF's letter map without saying which of the three a
// code is from: F0A3 can be ≤, ○ or □. The width tells, as each mark drawn has its own: these are its widths
// in thousandths of the size, from the first code given on, 0 for what it only draws a box for.
const STAND_IN_FONT = /^(?:open|star)symbol/;
const STAND_IN_WIDTHS = {
    'wingdings': [
        [0x21, 1029, 960], [0x28, 1051, 0, 965, 977], [0x3C, 811, 811, 0, 929, 929], [0x4A, 843, 843, 843, 0, 648, 0,
        0, 790, 855, 0, 817, 733, 711, 0, 701, 803], [0x5D, 896], [0x6C, 1000, 952, 762, 903, 928, 900, 878, 491,
        1000, 1000, 915, 608, 605, 0, 0, 932, 902, 542, 508, 0, 891, 891, 884, 911, 903, 881, 898, 879, 872, 875, 886,
        889, 908, 898, 908, 896, 896, 908, 901, 940, 884, 891], [0x9E, 261, 355, 345, 891, 891, 891, 0, 0, 952, 461,
        890, 0, 1000, 901, 869, 911, 898, 911, 911, 920, 898, 898, 953, 915, 902, 1000], [0xC3, 1000, 881, 1000, 908,
        908, 908, 908, 908], [0xD7, 807, 796, 796, 796, 885, 885, 877, 877, 1000, 1000, 896, 894, 776, 781, 811, 745,
        1000, 1000, 1000, 1000, 1000, 1000, 1000, 1000, 1000, 1000, 1000, 1000, 1000, 815, 815, 869, 778, 842, 476,
        386, 683, 828, 919, 925]
    ],
    'wingdings 2': [
        [0x24, 1029, 960, 960, 0, 425], [0x3E, 994, 994, 771, 771, 994, 994, 771, 771, 994, 994, 771, 771, 994, 994,
        771, 771, 0, 479, 787, 919, 925, 919, 919], [0x69, 891, 891, 884, 911, 903, 881, 898, 879, 872, 875, 886, 889,
        891, 891, 891, 891, 891, 891, 891, 891, 891, 891, 0, 0, 794], [0x85, 711, 711], [0x97, 1000, 958, 891, 891,
        891, 891, 0, 0, 345, 461, 792, 996, 890], [0xAB, 384, 560, 0, 656], [0xB4, 467, 561, 655, 905, 0, 0, 437,
        437], [0xBF, 768], [0xF3, 911]
    ],
    'symbol': [
        [0x21, 295, 714, 555, 656, 832, 777, 438, 389, 389, 507, 583, 250, 332, 250, 277, 500, 500, 500, 500, 500,
        500, 500, 500, 500, 500, 277, 277, 583, 794, 583, 443, 794, 767, 675, 722, 611, 632, 763, 625, 741, 333, 552,
        760, 699, 903, 732, 722, 785, 741, 556, 591, 610, 689, 438, 768, 645, 794, 640, 281, 862, 281, 698, 500, 0,
        630, 548, 548, 494, 433, 520, 564, 603, 329, 603, 548, 548, 576, 520, 548, 548, 520, 548, 603, 438, 576, 712,
        686, 493, 686, 494, 381, 396, 381, 794], [0xA0, 764, 620, 332, 794, 166, 751, 500, 775, 575, 693, 625, 1015,
        811, 407, 811, 401, 259, 794, 467, 794, 794, 712, 532, 0, 794, 794, 794, 794, 1000, 0, 0, 800, 822, 685, 794,
        834, 794, 794, 794, 794, 794, 794, 794, 794, 794, 794, 712, 712, 768, 819, 790, 790, 1000, 880, 532, 577, 648,
        332, 332, 927, 809, 602, 797, 602, 494, 332, 735, 735, 1000, 695], [0xF1, 334, 577, 577, 0, 577]
    ]
};
// Its bullet, which it also draws for some codes it doesn't know
const STAND_IN_BULLET = 411;

let pdfLibrary = null;

/**
 * Load pdf.js, once. The specifiers are relative to this script.
 * @returns {Promise<Object>} Its module
 */
function loadPdfLibrary() {
    if (!pdfLibrary) {
        // Its worker code registers itself for the main thread as it loads (see the top of this file)
        pdfLibrary = Promise.all([import('./vendor/pdfjs/pdf.min.mjs'), import('./vendor/pdfjs/pdf.worker.min.mjs')])
            .then(([library]) => library);
        // A load that failed (the page went offline) is tried again next time
        pdfLibrary.catch(() => { pdfLibrary = null; });
    }
    return pdfLibrary;
}

// Those who are told what pdf.js writes in the console, and the console's own functions meanwhile
const pdfMessageListeners = new Set();
const consoleFunctions = {};

/**
 * Be told what pdf.js finds wrong with a file: it says so only in the console, which doesn't show it
 * then. Everything else goes to the console as always.
 * @param {function(string)} listener
 * @returns {function()} Stops it
 */
function listenToPdfLibrary(listener) {
    if (pdfMessageListeners.size === 0) {
        for (const name of ['info', 'warn']) {
            const write = consoleFunctions[name] = console[name];
            console[name] = (...message) => {
                if (typeof message[0] !== 'string' || !/^(?:Info|Warning): /.test(message[0])) write.apply(console, message);
                else for (const tell of pdfMessageListeners) tell(message[0]);
            };
        }
    }
    pdfMessageListeners.add(listener);
    return () => {
        if (pdfMessageListeners.delete(listener) && pdfMessageListeners.size === 0) Object.assign(console, consoleFunctions);
    };
}

/**
 * The pdf.js options a file is opened with: nothing is requested over the network, and pictures
 * are decoded in JavaScript, since the page's policy allows neither connections nor WebAssembly
 * @param {Uint8Array} data - The file; pdf.js takes the buffer over
 * @returns {Object}
 */
function pdfOpenOptions(data) {
    const options = {
        data,
        verbosity: 5, // Everything it finds wrong: see listenToPdfLibrary
        fontExtraProperties: true,
        useWasm: false,
        useWorkerFetch: false,
        disableWorkerRendering: true,
        isOffscreenCanvasSupported: false,
        stopAtErrors: false
    };
    if (typeof document !== 'undefined') options.wasmUrl = new URL(PDF_DECODERS_FOLDER, document.baseURI).href;
    return options;
}

/** a then b: the matrix that maps through b first */
function multiplyMatrix(a, b) {
    return [
        a[0] * b[0] + a[2] * b[1], a[1] * b[0] + a[3] * b[1],
        a[0] * b[2] + a[2] * b[3], a[1] * b[2] + a[3] * b[3],
        a[0] * b[4] + a[2] * b[5] + a[4], a[1] * b[4] + a[3] * b[5] + a[5]
    ];
}

function mapPoint(m, x, y) {
    return [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
}

/** The least and the most of some numbers, however many: Math.min and Math.max take only so many at once */
const least = (values, start = Infinity) => values.reduce((a, b) => Math.min(a, b), start);
const most = (values, start = -Infinity) => values.reduce((a, b) => Math.max(a, b), start);

/** The box around some [x, y] points */
function boxAround(points) {
    const box = { x0: Infinity, y0: Infinity, x1: -Infinity, y1: -Infinity };
    for (const [x, y] of points) {
        box.x0 = Math.min(box.x0, x);
        box.y0 = Math.min(box.y0, y);
        box.x1 = Math.max(box.x1, x);
        box.y1 = Math.max(box.y1, y);
    }
    return box;
}

/** The box a matrix maps a rectangle's box to */
function mapBox(m, x0, y0, x1, y1) {
    return boxAround([mapPoint(m, x0, y0), mapPoint(m, x1, y0), mapPoint(m, x0, y1), mapPoint(m, x1, y1)]);
}

function intersectBoxes(a, b) {
    return { x0: Math.max(a.x0, b.x0), y0: Math.max(a.y0, b.y0), x1: Math.min(a.x1, b.x1), y1: Math.min(a.y1, b.y1) };
}

function unionBoxes(a, b) {
    return { x0: Math.min(a.x0, b.x0), y0: Math.min(a.y0, b.y0), x1: Math.max(a.x1, b.x1), y1: Math.max(a.y1, b.y1) };
}

const boxWidth = box => Math.max(0, box.x1 - box.x0);
const boxHeight = box => Math.max(0, box.y1 - box.y0);
const boxArea = box => boxWidth(box) * boxHeight(box);

/** The middle of a box */
const boxCenter = box => [(box.x0 + box.x1) / 2, (box.y0 + box.y1) / 2];

/** A box made larger by some room on each side */
const growBox = (box, room) => ({ x0: box.x0 - room, y0: box.y0 - room, x1: box.x1 + room, y1: box.y1 + room });

/** Whether a box lies in another */
const isWithin = (box, outer) => box.x0 >= outer.x0 && box.x1 <= outer.x1 && box.y0 >= outer.y0 && box.y1 <= outer.y1;

/** Whether a point is in a box */
const isInBox = (box, x, y) => x > box.x0 && x < box.x1 && y > box.y0 && y < box.y1;

/** Whether two boxes touch or overlap, allowing a gap between them */
function boxesTouch(a, b, gap = 0) {
    return a.x0 <= b.x1 + gap && b.x0 <= a.x1 + gap && a.y0 <= b.y1 + gap && b.y0 <= a.y1 + gap;
}

/**
 * Look up boxes by their top left corner, so each of many isn't compared with all the others
 * @returns {function(Object): Array<Object>} The boxes whose corner is at most `distance` from a box's
 *   across and down, and some a little further, in their own order
 */
function nearbyBoxes(boxes, distance) {
    const cells = new Map();
    const cellOf = ({ x0, y0 }) => [Math.floor(x0 / distance), Math.floor(y0 / distance)];
    boxes.forEach((box, i) => {
        const key = cellOf(box).join(' ');
        if (!cells.has(key)) cells.set(key, []);
        cells.get(key).push(i);
    });
    return box => {
        const [column, row] = cellOf(box);
        const found = [];
        for (let i = 0; i < 9; i++) for (const index of cells.get(`${column + i % 3 - 1} ${row + Math.floor(i / 3) - 1}`) || []) found.push(index);
        return found.sort((a, b) => a - b).map(index => boxes[index]);
    };
}

/** The box of a horizontal or vertical line */
function ruleBox({ horizontal, at, from, to }) {
    return horizontal ? { x0: from, x1: to, y0: at, y1: at } : { x0: at, x1: at, y0: from, y1: to };
}

/** The area a line without width covers once it is as wide as twice `half` */
function growAcross({ x0, y0, x1, y1 }, half) {
    return x1 - x0 >= y1 - y0 ? { x0, x1, y0: y0 - half, y1: y1 + half } : { x0: x0 - half, x1: x1 + half, y0, y1 };
}

/**
 * Merge boxes that touch, until none do: strips of one picture, strokes of one drawing
 * @param {?function(Object, Object): boolean} [areApart] - Whether two items that touch belong to different ones
 * @returns {Array<Object>} The merged boxes, each with the items in it as `parts`
 */
function mergeTouchingBoxes(items, gap, areApart = null) {
    let boxes = items.map(item => ({ x0: item.x0, y0: item.y0, x1: item.x1, y1: item.y1, dpi: item.dpi || 0, parts: [item] }));
    for (;;) {
        const merged = [];
        // From the top down, only the boxes that reach as far as the next one can touch it: a map's
        // tens of thousands of strokes aren't all compared with each other
        let open = [];
        for (const box of boxes.sort((a, b) => a.y0 - b.y0)) {
            open = open.filter(other => other.y1 + gap >= box.y0);
            const other = open.find(candidate => {
                if (!boxesTouch(candidate, box, gap)) return false;
                if (!areApart) return true;
                const pairs = candidate.parts.flatMap(part => box.parts.filter(own => boxesTouch(part, own, gap)).map(own => [part, own]));
                return pairs.length === 0 || pairs.some(([part, own]) => !areApart(part, own));
            });
            if (!other) {
                merged.push(box);
                open.push(box);
                continue;
            }
            const [large, small] = other.parts.length >= box.parts.length ? [other.parts, box.parts] : [box.parts, other.parts];
            for (const part of small) large.push(part);
            Object.assign(other, unionBoxes(other, box), { dpi: Math.max(other.dpi, box.dpi), parts: large });
        }
        // A grown box can reach one it didn't touch before
        if (merged.length === boxes.length) return merged;
        boxes = merged;
    }
}

/**
 * Read a TrueType or OpenType font's own record of its style, for fonts whose PDF name says nothing
 * @param {?Uint8Array} data - The font file pdf.js built from the embedded one
 * @returns {{family: ?string, bold: boolean, italic: boolean}}
 */
function readFontStyle(data) {
    const style = { family: null, bold: false, italic: false };
    if (!data || data.length < 12) return style;
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    try {
        const tables = {};
        const count = view.getUint16(4);
        for (let i = 0; i < count; i++) {
            const entry = 12 + i * 16;
            const tag = String.fromCharCode(...[0, 1, 2, 3].map(k => view.getUint8(entry + k)));
            tables[tag] = { offset: view.getUint32(entry + 8), length: view.getUint32(entry + 12) };
        }
        if (tables.head) {
            const macStyle = view.getUint16(tables.head.offset + 44);
            style.bold = (macStyle & 1) !== 0;
            style.italic = (macStyle & 2) !== 0;
        }
        if (tables['OS/2'] && view.getUint16(tables['OS/2'].offset + 4) >= 600) style.bold = true;
        if (tables.post && view.getInt32(tables.post.offset + 4) !== 0) style.italic = true;
        if (tables.name) {
            const start = tables.name.offset;
            const strings = start + view.getUint16(start + 4);
            for (let i = 0; i < view.getUint16(start + 2) && !style.family; i++) {
                const record = start + 6 + i * 12;
                if (view.getUint16(record + 6) !== 1) continue; // Name ID 1: the family
                const wide = view.getUint16(record) !== 1; // Every platform but the Macintosh writes UTF-16
                const length = view.getUint16(record + 8);
                const offset = strings + view.getUint16(record + 10);
                let name = '';
                for (let k = 0; k < length; k += wide ? 2 : 1) {
                    name += String.fromCharCode(wide ? view.getUint16(offset + k) : view.getUint8(offset + k));
                }
                style.family = name.trim().replace(SUBSET_TAG, '') || null;
                style.isTagged = SUBSET_TAG.test(name.trim());
            }
        }
    } catch (error) {
        // A table that points past the end: whatever was read before it stands
    }
    return style;
}

// The tag before the name of a font of which only some letters are embedded. There are two where a PDF
// program did so to another's file, and Firefox writes a CJK letter for the second one's plus sign, here
// also with its bytes read as Latin-1
const SUBSET_TAG = /^(?:[A-Z]{6}(?:\+|\uFF0B|\u5F2B|\u00E5\u00BC\u00AB))+/;

/**
 * The font text is written in: its family as the UYAP editor would know it, and its style
 * @param {Object} font - pdf.js's font object
 * @returns {{name: string, family: string, known: boolean, usual: boolean, bold: boolean, italic: boolean, symbol: ?string, standsIn: boolean}}
 *   known is false when the PDF doesn't say which font it is and the family is a guess; usual is
 *   true for a font of PDF_FONT_FAMILIES. symbol names the SYMBOL_FONTS table that reads the
 *   characters of a symbol font, 'dingbats' for ZAPF_DINGBATS and 'other' for one without a table; standsIn: see
 *   STAND_IN_WIDTHS.
 */
function describePdfFont(font) {
    const name = String((font && font.name) || '').replace(SUBSET_TAG, '').replace(/#20/g, ' ');
    const result = { name, family: 'Times New Roman', known: true, usual: false, bold: false, italic: false, symbol: null, standsIn: false };
    const styled = value => ({
        bold: /bold|black|heavy|demi(?!light)|,b/i.test(value) || /[-,](?:bd|bdita?|b|bi)$/i.test(value),
        italic: /italic|oblique|kursiv/i.test(value) || /[-,](?:ita?|bdita?|i|bi)$/i.test(value)
    });

    let source = name;
    const style = styled(name);
    const own = readFontStyle(font && font.data);
    if (!name || [name, name.replace(/[\s,-].*$/, '')].some(value => ANONYMOUS_FONT.test(value))) {
        source = own.family && !ANONYMOUS_FONT.test(own.family) ? own.family : '';
        style.bold = style.bold || own.bold || styled(source).bold;
        style.italic = style.italic || own.italic || styled(source).italic;
    }
    const compact = source.toLowerCase().replace(/[\s_-]/g, '');
    const tex = TEX_FONTS.find(([pattern]) => pattern.test(compact));
    result.bold = style.bold || Boolean(font && (font.bold || font.black)) || Boolean(tex && /^(?:cm|sf)(?:ss)?b/.test(compact));
    result.italic = style.italic || Boolean(font && font.italic) || Boolean(tex && /^(?:cm|sf)(?:bx)?(?:ti|sl)|^cmmi/.test(compact));

    if (/^wingdings2/.test(compact)) result.symbol = 'wingdings 2';
    else if (OTHER_SYMBOL_FONTS.test(compact) || ICON_FONT.test(source)) result.symbol = 'other';
    else if (/^wingdings/.test(compact)) result.symbol = 'wingdings';
    else if (/^symbol/.test(compact)) result.symbol = 'symbol';
    else if (/^(?:itc)?zapfdingbats|^dingbats|^d050000l/.test(compact)) result.symbol = 'dingbats';

    result.standsIn = STAND_IN_FONT.test(compact);

    const family = PDF_FONT_FAMILIES.find(([pattern]) => pattern.test(compact));
    const base = source.replace(/[-,].*$/, '').replace(/(?:PS)?MT$/, '');
    const isSame = (a, b) => a.replace(/[\s_-]/g, '').toLowerCase() === b.replace(/[\s_-]/g, '').toLowerCase();
    result.usual = Boolean(family);
    if (family) {
        result.family = family[1];
    } else if (tex) {
        result.family = tex[1];
        result.known = false;
    } else if (result.symbol || source === '') {
        // Nothing names it: serif, sans-serif or monospaced, as pdf.js draws it
        // (All widths alike say nothing where there is only one letter)
        const isLone = Boolean(font && font.isType3Font) && Object.keys(font.widths || {}).length === 1;
        const fallback = (font && (isLone ? (font.isSerifFont ? 'serif' : 'sans-serif') : font.fallbackName)) || 'serif';
        result.family = fallback === 'monospace' ? 'Courier New' : (fallback === 'sans-serif' ? 'Arial' : 'Times New Roman');
        result.known = Boolean(result.symbol);
    } else if (own.family && !own.isTagged && isSame(own.family, base)) {
        // The font's own record has the spaces its PDF name lacks (a tagged one is that name again)
        result.family = own.family;
    } else {
        // Another font, by its own name: "PalatinoLinotype-Bold" is "Palatino Linotype"
        result.family = (base.match(FONT_NAME_WORDS) || []).join(' ').replace(/\s+/g, ' ').trim() || 'Times New Roman';
    }
    return result;
}

/** The character a symbol font draws for a code, or null when its table lacks it */
function symbolCharacter(table, code) {
    if (table === 'other') return null;
    return (table === 'dingbats' ? ZAPF_DINGBATS : SYMBOL_FONTS[table])[code] || null;
}

/**
 * The character of Symbol, Wingdings or Wingdings 2 a font standing in for them draws, see STAND_IN_WIDTHS
 * @param {number} width - The glyph's, in thousandths of the size
 * @returns {?string} Null where the width fits none of them, or two alike
 */
function standInCharacter(code, width) {
    if (Math.abs(width - STAND_IN_BULLET) <= 1) return '•';
    const fits = Object.entries(STAND_IN_WIDTHS).map(([table, runs]) => {
        const run = runs.find(([start, ...widths]) => code >= start && code < start + widths.length);
        return { symbol: symbolCharacter(table, code), off: run && run[code - run[0] + 1] ? Math.abs(run[code - run[0] + 1] - width) : Infinity };
    }).filter(({ off }) => off <= 2).sort((a, b) => a.off - b.off);
    if (fits.length === 0 || (fits[1] && fits[1].off === fits[0].off && fits[1].symbol !== fits[0].symbol)) return null;
    return fits[0].symbol;
}

/**
 * The text a glyph stands for, or null when the PDF doesn't say: its font has no map to Unicode,
 * or maps it to a private code no symbol table knows
 * @param {Object} glyph - pdf.js's glyph
 * @param {{symbol: ?string, known: boolean, usual: boolean, standsIn: boolean}} style - The font, see describePdfFont
 * @returns {?string} '' for a character that shows nothing
 */
function glyphText(glyph, style) {
    const text = glyph.unicode;
    if (typeof text !== 'string' || text === '') return null;
    let result = '';
    for (const char of text) {
        const code = char.codePointAt(0);
        const isPrivate = code >= 0xE000 && code <= 0xF8FF;
        if (isPrivate || (style.symbol && style.symbol !== 'symbol' && code < 0x100 && code > 0x20)) {
            // Symbol fonts' codes, F020 to F0FF or their low byte alone. In an ordinary font, or one
            // without a name, they are Word's bullets; in a font of its own (icons) they mean
            // whatever that font draws.
            if (isPrivate && (code < 0xF020 || code > 0xF0FF)) return null;
            const low = code & 0xFF;
            let tables = [];
            if (style.symbol) tables = [style.symbol];
            else if (low === 0xB7) tables = ['symbol'];
            else if (style.usual || !style.known) tables = ['wingdings', 'symbol'];
            const symbol = style.standsIn ? standInCharacter(low, glyph.width) : tables.map(table => symbolCharacter(table, low)).find(Boolean);
            if (!symbol) return null;
            result += symbol;
        } else if (code === 0x09 || code === 0x0A || code === 0x0D) {
            result += ' ';
        } else if (code < 0x20 || (code >= 0x7F && code < 0xA0) || code >= 0xFFFD && code <= 0xFFFF) {
            return null;
        } else if ((code >= 0xFB00 && code <= 0xFB06) || (code >= 0xFB1D && code <= 0xFDFF) || (code >= 0xFE70 && code <= 0xFEFC)) {
            result += char.normalize('NFKC'); // Joined letters (ff, fi, fl...), and Arabic letters by their shape in a word
        } else if (/\p{Zs}/u.test(char)) {
            result += ' ';
        } else if (code === 0xAD) {
            // A soft hyphen the page has room for is one that is seen: many fonts name their hyphen so
            if (glyph.width > 0) result += '-';
        } else if (code !== 0x200B && code !== 0x200C && code !== 0x200D && code !== 0xFEFF && code !== 0x2060) {
            result += char;
        }
    }
    return result;
}

const RIGHT_TO_LEFT = /[\p{Script=Hebrew}\p{Script=Arabic}\p{Script=Syriac}\p{Script=Thaana}]/u;

// Brackets and quotation marks, each with the one that closes or opens what it does
const MIRRORED = { '(': ')', ')': '(', '[': ']', ']': '[', '{': '}', '}': '{', '\u00AB': '\u00BB', '\u00BB': '\u00AB', '\u2039': '\u203A', '\u203A': '\u2039', '<': '>', '>': '<' };

/**
 * Put letters that stand left to right on a page in the order they are read, where some are Hebrew
 * or Arabic: a simple form of the Unicode bidirectional algorithm, for one line
 * @param {Array<{text: string}>} items - Letters and spaces, by position
 * @param {boolean} isRightToLeft - Whether the text around the line reads right to left
 * @returns {Array<{item: {text: string}, isRight: boolean}>} isRight: read right to left
 */
function inReadingOrder(items, isRightToLeft) {
    if (!items.some(({ text }) => RIGHT_TO_LEFT.test(text))) return items.map(item => ({ item, isRight: false }));
    // R and L: letters read right to left and left to right; D: numbers; null: what takes its neighbours' side
    const sides = items.map(({ text }) => (/\p{L}/u.test(text) ? (RIGHT_TO_LEFT.test(text) ? 'R' : 'L') : (/\p{Nd}/u.test(text) ? 'D' : null)));
    // The dots, commas and strokes in 1.250,00 and 01/02/2026 are the number's
    sides.forEach((side, i) => {
        if (side === null && /^[.,:/-]$/.test(items[i].text) && sides[i - 1] === 'D' && sides[i + 1] === 'D') sides[i] = 'D';
    });
    const base = isRightToLeft || !sides.includes('L') ? 'R' : 'L';
    const letterFrom = (i, step) => {
        while (i >= 0 && i < sides.length && sides[i] !== 'R' && sides[i] !== 'L') i += step;
        return sides[i] || base;
    };
    const resolved = sides.map((side, i) => {
        if (side === 'R' || side === 'L') return side;
        const before = letterFrom(i, -1);
        return before === letterFrom(i, 1) ? before : base;
    });
    /** Reverse each stretch of items `isIn` holds for */
    const reverse = (entries, isIn) => {
        const result = [];
        for (let i = 0; i < entries.length;) {
            let end = i;
            while (end < entries.length && isIn(entries[end])) end++;
            if (end > i) result.push(...entries.slice(i, end).reverse());
            else result.push(entries[end++]);
            i = end;
        }
        return result;
    };
    const entries = items.map((item, i) => ({ item, isRight: resolved[i] === 'R', isNumber: sides[i] === 'D' }));
    // What reads right to left is turned around, and the numbers in it back again
    const turned = reverse(entries, entry => base === 'R' || entry.isRight);
    return reverse(turned, entry => (base === 'R' && !entry.isRight) || (entry.isRight && entry.isNumber));
}

/** A pdf.js color ('#rrggbb') as '#RRGGBB', or null for a pattern */
function pdfColor(value) {
    return typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value) ? value.toUpperCase() : null;
}

/** How bright a '#RRGGBB' color is, 0 (black) to 255 (white) */
function brightness(color) {
    const channel = i => parseInt(color.substring(i, i + 2), 16);
    return 0.299 * channel(1) + 0.587 * channel(3) + 0.114 * channel(5);
}

/** Letters as words, in the order they were drawn, before there are lines to go by */
function drawnWords(chars) {
    const words = [];
    let previous = null;
    for (const char of chars) {
        if (char.text === ' ') {
            previous = null;
            continue;
        }
        const goesOn = previous && Math.abs(char.y - previous.y) < previous.size * 0.5 &&
            Math.abs(char.x0 - previous.x1 - previous.spaced) < previous.size * 0.18;
        if (goesOn) words[words.length - 1].push(char);
        else words.push([char]);
        previous = char;
    }
    return words;
}

// Turkish letters whose number in a font's map lost its first half (0131 written 31), as Ghostscript
// leaves some, or is one too high as well: the characters they are read as, the capital first. And its
// apostrophe
const CUT_LETTERS = { '9': '’', '0': 'İ', '1': 'İı', '2': 'ı', '^': 'Ş', '_': 'Şş', '`': 'ş', '\x1E': 'Ğ', '\x1F': 'Ğğ', ' ': 'ğ' };

/**
 * The other text a page gives for what is drawn in some stretches (ActualText), by the place of the
 * operators that draw it
 * @param {Object} OPS - pdf.js's operators by name
 * @param {{fnArray: Array<number>, argsArray: Array}} operators - The page's
 * @param {function(): Promise<?Array<{tag: string, text: ?string}>>} readMarks - See PdfFile.markedContent;
 *   asked only when the page can have such text
 * @returns {Promise<Map<number, {text: string}>>} Empty unless both have the same stretches
 */
async function givenTexts(OPS, { fnArray, argsArray }, readMarks) {
    const found = new Map();
    // Annotations come after the page's own content, which is what is read
    const end = fnArray.indexOf(OPS.beginAnnotation);
    const tags = [];
    let isLikely = false;
    const each = visit => {
        for (let i = 0; i < (end < 0 ? fnArray.length : end); i++) visit(fnArray[i], argsArray[i] || [], i);
    };
    each((operator, [tag, id]) => {
        if (operator === OPS.beginMarkedContent) tags.push(String((tag && tag.name) || tag));
        if (operator !== OPS.beginMarkedContentProps || tag === 'OC') return;
        tags.push(tag);
        // A stretch with a number is a part of the document's structure, one without says more of it
        isLikely = isLikely || ((id === null || id === undefined) && tag !== 'Artifact');
    });
    if (!isLikely) return found;
    const marks = await readMarks();
    if (!marks || marks.length !== tags.length || marks.some(({ tag }, i) => tag !== tags[i])) return found;
    let next = 0;
    const open = [];
    each((operator, [tag], i) => {
        if (operator === OPS.beginMarkedContent || operator === OPS.beginMarkedContentProps) {
            const text = operator === OPS.beginMarkedContentProps && tag === 'OC' ? null : marks[next++].text;
            open.push(text === null ? open[open.length - 1] || null : { text });
        } else if (operator === OPS.endMarkedContent) {
            open.pop();
        } else if (operator === OPS.showText && open[open.length - 1]) {
            found.set(i, open[open.length - 1]);
        }
    });
    return found;
}

/**
 * About how wide a letter is, in ems, for a font that isn't in the file and whose letters the file gives
 * no width
 */
function usualWidth(text, isMonospaced) {
    if (isMonospaced) return 0.6;
    const widths = Array.from(text, sign => (/[iıjl.,:;'|!’‘·]/.test(sign) ? 0.28 : /[Iİrtf()[\]{}\-/\\"“”°]/.test(sign) ? 0.36 : /[mwMW%@—]/.test(sign) ? 0.85 : /[A-ZÇĞÖŞÜ&]/.test(sign) ? 0.68 : 0.5));
    return widths.reduce((all, width) => all + width, 0);
}

/** End letters whose width was guessed (see usualWidth) where the next one on their line starts */
function trimGuessedWidths(chars) {
    chars.forEach((char, i) => {
        const next = chars[i + 1];
        if (!char.isGuessed || !next || next.angle !== char.angle || Math.abs(next.y - char.y) > char.size * 0.1) return;
        if (next.x0 < char.x1 && next.x0 >= char.x0) char.x1 = next.x0;
    });
}

/**
 * Whether two texts can be of one glyph, as far as that can be told: a letter or digit isn't drawn as
 * another one, or as a sign. A letter of another script can look the same, and an accent can be missing.
 */
function canLookAlike(drawn, given) {
    const plain = text => text.normalize('NFKD').replace(/\p{M}/gu, '').toLowerCase().replace(/ı/g, 'i');
    const [a, b] = [plain(drawn), plain(given)];
    const isLatin = text => /^[\p{Script=Latin}\p{N}\p{P}\p{S}]*$/u.test(text);
    return !(/[a-z\d]/.test(a) || /[a-z\d]/.test(b)) || !isLatin(a) || !isLatin(b) || a.startsWith(b) || b.startsWith(a);
}

/**
 * Take the text the file gives for a letter or two (see givenTexts) for those letters: a font that draws
 * two characters alike has one of them in its map, and the file says so where it means the other. Its
 * accent, drawn on its own, is part of it. For more than that, or where the page plainly shows something
 * else (a block or a star for a digit), the given text can be anything, so what the page shows is kept.
 * @returns {Array<Object>} The letters without the accents that became part of another
 */
function writeGivenLetters(chars) {
    const stretches = new Map();
    for (const char of chars) if (char.given) stretches.set(char.given, [...(stretches.get(char.given) || []), char]);
    const joined = new Set();
    for (const [{ text: given, drawn }, own] of stretches) {
        // One of which only a part shows gives nothing away
        if (own.length !== drawn || own.length > 3) continue;
        const text = /[\uE000-\uF8FF]/.test(given) ? null : glyphText({ unicode: given.normalize('NFC').replace(/\p{Cf}/gu, ''), width: 0 }, { symbol: null, usual: false, known: true });
        const letter = own.reduce((a, b) => (b.x1 - b.x0 > a.x1 - a.x0 ? b : a));
        const isSpace = Boolean(text) && text.trim() === '';
        if (!text || (isSpace && !letter.unread) || (letter.font.symbol && !letter.unread)) continue;
        // What the usual codes draw in a font that isn't in the file is known
        if (!letter.unread && !letter.font.embedded && !letter.font.isType3 && !letter.font.composite) continue;
        const signs = text.match(/\P{M}\p{M}*/gu);
        // A bracket is drawn the way it looks, which in Arabic isn't the way it is written
        if (signs && signs.length === 1 && MIRRORED[text] === letter.text) continue;
        const write = (char, value) => Object.assign(char, { text: value, unread: false, soft: false, isGiven: true, isRecoded: true });
        // As many as are drawn: "fl", whose first letter the font's map calls "fl"
        if (signs && own.length > 1 && signs.length === own.length) {
            const isLikely = own.every((char, i) => char.unread || char.text.includes(signs[i]));
            if (isLikely && !isSpace && !RIGHT_TO_LEFT.test(text)) own.forEach((char, i) => write(char, signs[i]));
            continue;
        }
        const isOver = char => char === letter || Math.min(char.x1, letter.x1) - Math.max(char.x0, letter.x0) >= (char.x1 - char.x0) * 0.5;
        if (!signs || signs.length > (own.length > 1 ? 1 : 3) || !own.every(isOver) || BLOCKS[letter.text]) continue;
        if (!letter.unread && !isSpace && !canLookAlike(letter.text, text)) continue;
        write(letter, isSpace ? ' ' : text);
        for (const char of own) if (char !== letter) joined.add(char);
    }
    return joined.size > 0 ? chars.filter(char => !joined.has(char)) : chars;
}

/** Whether a glyph is as wide as fonts make their space, in ems */
const isSpaceWide = width => width > 0.15 && width < 0.4;

/**
 * What a font is known by when the file is read again: its name alone isn't enough, as documents put
 * together into one PDF have fonts of the same name with other numbers. pdf.js counts them in order
 */
const sameFontKey = ({ key, id }) => `${key} ${String(id).replace(/^g_d\d+_/, '')}`;

// The letters Word 2007 and 2010 name wrongly in a font's map: Turkish ones that stand next to each
// other among the glyphs of Microsoft's fonts, but not in Unicode
const GLYPH_NEIGHBORS = 'ĞğİŞş';

/**
 * Find the Turkish letters a font's map gives as others. Word 2007 and 2010 write glyphs that follow each
 * other as a range that counts up from the first one's letter, so after `Ğ` and `ğ` the map has `İ`, `Ş`
 * and `ş` as `Ġ`, `ġ` and `Ģ`; after `İ`, `Ş` and `ş` are `ı` and `Ĳ`.
 * @param {Map<number, string>} map - The letters by code
 * @param {?function(): Promise<?Map<number, Set<string>>>} readGlyphs - See PdfFile.fonts: asked only when
 *   the map has letters Turkish doesn't
 * @returns {Promise<Map<number, string>>} The right letters by code; '?Ş' for an `ı` that may be an `Ş`,
 *   which only the letters around it tell
 */
async function misnamedLetters(map, readGlyphs) {
    const letters = [...map];
    const found = new Map();
    const isAfterCapital = code => map.get(code - 1) === 'İ';
    const isTwice = letters.filter(([, text]) => text === 'ı').length > 1;
    const odd = letters.filter(([code, text]) => /^[ĠġĢĲ]$/.test(text) || (text === 'ı' && (isTwice || isAfterCapital(code))));
    if (odd.length === 0) return found;
    // The embedded font itself tells, if it still has its table of letters
    const glyphs = readGlyphs ? await readGlyphs() : null;
    const unknown = odd.filter(([code, text]) => {
        const own = glyphs && glyphs.get(code);
        const right = own && !own.has(text) && [...own].find(letter => /^[ĞğİıŞş]$/.test(letter));
        if (right) found.set(code, right);
        return !own;
    });
    // Else such a run, in a font that has none of the letters it hides
    for (const [first, text] of unknown.length > 0 ? letters : []) {
        const at = GLYPH_NEIGHBORS.indexOf(text);
        if (at < 0 || at > 2) continue;
        const run = [...GLYPH_NEIGHBORS.slice(at)].map((right, i) => ({ code: first + i, right, read: String.fromCharCode(text.charCodeAt(0) + i) }))
            .filter(({ code, right, read }) => read !== right && map.get(code) === read);
        const isHidden = run.every(({ code, right }) => !letters.some(([, other]) => other === right) && unknown.some(([own]) => own === code));
        // (An `ı` after `İ` is right in a font that numbers its letters as it likes, unless there are more signs)
        const isSure = isTwice || run.some(({ read }) => read === 'Ĳ');
        if (isHidden) for (const { code, right, read } of run) if (!found.has(code)) found.set(code, read === 'ı' && !isSure ? `?${right}` : right);
    }
    return found;
}

/**
 * Learn what the file says of a font's letters. Sets its map: the letters by code, or null if there is
 * none or it isn't known; isNumbered: whether that map shows the font numbers its letters as it likes,
 * so a code it lacks tells nothing; isUndeclared: a TrueType font of single bytes that says nothing
 * at all of its letters; and misnamed: see misnamedLetters.
 * @param {Object} font - See PdfPageInterpreter.fontNamed
 * @param {Object} letters - inFile: see PdfFile.fonts; known: what a first reading of the pages found
 *   of the fonts, by sameFontKey, or null: see PdfParser.lateFonts
 */
async function learnLetters(font, { inFile, known }) {
    if (font.map !== undefined) return;
    font.map = null;
    const own = inFile.get(font.key) || [];
    const maps = await Promise.all(own.map(entry => entry.readMap()));
    // Of several fonts with one name, only what is said of all of them
    if (maps.length > 0 && maps.every(map => map && map.size > 0)) {
        font.map = maps.length === 1 ? maps[0] : new Map([...maps[0]].filter(([code]) => maps.every(map => map.has(code))));
        const isNumbered = map => {
            const low = [...map].filter(([code, text]) => code < 0x250 && !/^[\s\0-\x1F\xAD-]*$/.test(text));
            return low.filter(([code, text]) => text !== String.fromCharCode(code)).length > low.length / 2;
        };
        font.isNumbered = maps.every(isNumbered);
        // Which of them this is, and so which codes it lacks, isn't known
        if (maps.length > 1 && maps.some(map => map.size !== font.map.size)) font.isNumbered = false;
        if (font.composite) {
            const [first, ...others] = await Promise.all(maps.map((map, i) => misnamedLetters(map, own[i].readGlyphs)));
            font.misnamed = new Map([...first].filter(([code, letter]) => others.every(other => other.get(code) === letter)));
        }
    }
    font.isUndeclared = own.length > 0 && !font.composite && own.every(entry => entry.type === '/TrueType' && !entry.hasEncoding && !entry.hasMap && entry.isSymbolic);
    font.hasEncoding = own.length === 0 || own.some(entry => entry.hasEncoding);
    const before = known && known.get(sameFontKey(font));
    if (!before) return;
    for (const [code, entry] of before.codes) if (!font.codes.has(code)) font.codes.set(code, entry);
    Object.assign(font, { isUnnamed: before.isUnnamed, cut: before.cut, repaired: before.repaired });
}

/**
 * Find the letters a PDF doesn't identify although pdf.js gives a character for them. A font can
 * number its glyphs as it likes and say in a map (ToUnicode) which letter each number stands for;
 * for one the map lacks, pdf.js gives the character whose Unicode number that happens to be, so
 * "ş" reads "ġ" and "DAVA" reads "'$9$". Those are marked unread. Spaces the map lacks, or maps
 * to a control character, are put right: they show nothing, and their width tells them.
 * @param {Array<Object>} chars - A page's letters (see PdfPageInterpreter)
 * @returns {Array<string>} The letters a damaged map gave that were put right, as 'read → written'
 */
function markUnidentified(chars) {
    const byFont = new Map();
    for (const char of chars) {
        if (!byFont.has(char.font)) byFont.set(char.font, []);
        byFont.get(char.font).push(char);
    }
    const repaired = [...byFont].flatMap(([font, own]) => [...renameLetters(font, own), ...(font.composite ? repairCutLetters(font, own, chars) : [])]);
    const words = drawnWords(chars);
    for (const [font, own] of byFont) {
        const { codes: unidentified, isAll } = unidentifiedCodes(font, words);
        font.trusted = font.trusted || new Set();
        for (const char of own) {
            if (char.isGiven) continue;
            if (char.isRepaired || !unidentified.has(char.code)) {
                if (!char.unread && char.text !== ' ') font.trusted.add(char.code);
                continue;
            }
            char.text = '\uFFFD';
            char.unread = true;
            // Pages before this one, where there was less of the font to go by, took it for a letter
            if (font.trusted.has(char.code)) font.isLate = true;
        }
        if (isAll) font.isUnnamed = true;
        for (const code of new Set(own.map(char => char.code))) font.codes.get(code).drawn = true;
        // Only where the font's letters are known: in another, any code can be a letter's
        const codes = [...font.codes.keys()];
        const known = codes.filter(code => !unidentified.has(code) && !font.codes.get(code).unread).length;
        for (const char of own) {
            const { text, raw, width } = font.codes.get(char.code);
            if (char.unread && known > codes.length / 2 && /^[\0-\x20]$/.test(text) && isSpaceWide(width) &&
                (!raw || char.code === 3 || char.code === 32)) {
                char.text = ' ';
                char.unread = false;
            }
        }
    }
    return repaired;
}

/**
 * Put right the letters of a font whose map names others for them, see misnamedLetters
 * @param {Array<Object>} own - The page's letters in this font
 * @returns {Array<string>} What was put right, as 'read → written'
 */
function renameLetters(font, own) {
    const repaired = [];
    if (!font.misnamed || font.misnamed.size === 0) return repaired;
    // An `ı` that is never but among capitals is none
    const isCapital = ({ text }) => /^\p{Lu}$/u.test(text);
    const isAmongCapitals = code => {
        const words = drawnWords(own).filter(word => word.some(char => char.code === code));
        return words.every(word => word.length > 1 && word.every(char => char.code === code || !/^\p{L}/u.test(char.text) || isCapital(char)) && word.some(isCapital));
    };
    const letters = new Map([...font.misnamed].filter(([code, letter]) => letter.length === 1 || isAmongCapitals(code)).map(([code, letter]) => [code, letter.slice(-1)]));
    for (const char of own) {
        const letter = letters.get(char.code);
        if (!letter || char.isGiven || char.unread) continue;
        if (char.text !== letter) repaired.push(`${char.text} → ${letter}`);
        Object.assign(char, { text: letter, isRepaired: true });
        Object.assign(font.codes.get(char.code), { text: letter, raw: false });
    }
    return repaired;
}

/**
 * Put right the letters of a font whose map lost the first half of some numbers: "Davalı Şahin" reads
 * "Daval1 _ahin". The damage shows where two of the font's codes claim one sign and one of them
 * stands inside words, or where a sign stands inside several words that are Turkish without it. A
 * letter that can't be told from its capital is marked unread. A `ğ` follows a vowel, which most spaces
 * don't: fonts can have several spaces, and wide ones.
 * @param {Object} font - font.cut keeps what was seen of each such code, on this page and those before
 * @param {Array<Object>} own - The page's letters in this font
 * @param {Array<Object>} chars - All the page's letters
 * @returns {Array<string>} What was put right, as 'read → written'
 */
function repairCutLetters(font, own, chars) {
    const claims = new Map();
    for (const [code, { text, raw }] of font.codes) if (CUT_LETTERS[text] && !raw) claims.set(text, [...(claims.get(text) || []), code]);
    const isShared = text => claims.get(text).length > 1;
    const signs = new Map();
    for (const [text, codes] of claims) {
        for (const code of codes) {
            // A space, or one mapped to a control character, is as wide as one
            if (/[\0-\x20]/.test(text) && (isSpaceWide(font.codes.get(code).width) || (text === ' ' && !isShared(text)))) continue;
            signs.set(code, text);
        }
    }
    if (signs.size === 0) return [];
    font.cut = font.cut || new Map();
    const signOf = char => (char && char.font === font && !char.isGiven ? signs.get(char.code) : undefined);
    const candidates = own.filter(signOf);
    if (candidates.length === 0) return [];
    // Spaces among them would break the words
    const texts = new Map(candidates.map(char => [char, char.text]));
    for (const char of candidates) if (char.text === ' ') char.text = '\uFFFD';
    const isLetter = char => Boolean(char) && !char.unread && !signOf(char) && /\p{L}/u.test(char.text);
    const isPart = char => isLetter(char) || Boolean(signOf(char));
    const smallOf = sign => CUT_LETTERS[sign].slice(-1);
    for (const word of drawnWords(chars)) {
        if (!word.some(signOf)) continue;
        const isCapital = word.every(char => !isLetter(char) || /\p{Lu}/u.test(char.text));
        const text = word.map(char => (signOf(char) ? (isCapital ? CUT_LETTERS[signOf(char)][0] : smallOf(signOf(char))) : char.text)).join('');
        const isAddress = /[@/\\]|\p{Ll}{2}\.\p{Ll}/u.test(text);
        word.forEach((char, i) => {
            if (!signOf(char)) return;
            if (!font.cut.has(char.code)) font.cut.set(char.code, { inside: new Set(), begins: new Set(), ends: new Set(), count: 0, apart: 0, astray: 0, small: 0, capital: 0 });
            const seen = font.cut.get(char.code);
            seen.count++;
            const [before, after] = [word[i - 1], word[i + 1]];
            if (/[\0-\x20]/.test(signOf(char)) && !(before && (/[aeıioöuüâîû]/iu.test(before.text) || /\d/.test(signOf(before) || '')))) seen.astray++;
            const previous = word.slice(0, i).reverse().find(isLetter);
            const next = word.slice(i + 1).find(isLetter);
            const letters = word.filter(isLetter).length;
            if (isAddress || !letters || word.some(other => !signOf(other) && /\p{N}/u.test(other.text))) seen.apart++;
            else if (isPart(before) && isPart(after) && letters > 1) seen.inside.add(text);
            else if (isPart(after) && !isPart(before) && !(before && /[\p{N}.,]/u.test(before.text) && !isLetter(word[i - 2]))) {
                if (letters > 1) seen.begins.add(text.replace(/^ı/, 'i'));
            } else if (isPart(before) && !isPart(after) && !/\p{N}/u.test(after ? after.text : '')) {
                if (letters > 2) seen.ends.add(text);
            } else if (/\d/.test(signOf(char)) || !(isLetter(word[i - 2]) || isLetter(word[i + 2]))) seen.apart++; // Not the _ of "A._."
            // The letter before it, the one two on in "A.Ş.", or the one after it when it isn't the first
            const beside = isPart(before) ? previous || next : !isPart(after) ? word[i - 2] || word[i + 2] : null;
            if (beside && /\p{Ll}/u.test(beside.text)) seen.small++;
            else if (/\p{Lu}/u.test((beside || {}).text || '') || (isPart(after) && next && /\p{Lu}/u.test(next.text))) seen.capital++;
        });
    }
    for (const char of candidates) char.text = texts.get(char);

    const isTurkish = words => [...words].filter(looksTurkish).length;
    const entries = [...signs].filter(([code]) => font.cut.has(code)).map(([code, sign]) => ({ code, sign, ...font.cut.get(code) }))
        .filter(({ sign, inside, begins, ends, count, apart, astray }) => apart <= count * 0.1 && astray <= count * 0.1 &&
            // A digit can begin or end a word that has letters too, as in "1inci"
            (isShared(sign) || /\D/.test(sign) || inside.size > 0 || isTurkish(begins) + isTurkish(ends) > 0));
    // No font calls a letter a control character, or two of its letters by one digit
    const isDamaged = entries.some(({ code, sign, inside, ends, apart }) => {
        if (sign < ' ') return apart === 0 && inside.size > 0;
        // Two words run together can look like one with a ğ: other letters have to show the damage
        if (sign === ' ') return false;
        // Endings alone can be the numbers of notes: "karar1"
        if (!isShared(sign)) return apart === 0 && inside.size > 0 && inside.size + ends.size > 2 && isTurkish(inside) + isTurkish(ends) > 1;
        return isTurkish(inside) + isTurkish(ends) > 0 || (apart === 0 && inside.size > 1 &&
            entries.some(other => other.sign === sign && other.code !== code && other.apart === 0));
    });
    if (!isDamaged) return [];
    const letters = new Map();
    const isTaken = letter => [...letters.values()].includes(letter);
    const found = entries.filter(({ sign, inside, begins, ends, apart }) => inside.size + begins.size + ends.size > 0 || (apart === 0 && isShared(sign)));
    for (const { code, sign, small, capital } of found) {
        const [first, last] = [CUT_LETTERS[sign][0], smallOf(sign)];
        letters.set(code, first === last ? first : small > 0 && small >= capital ? last : capital > 0 ? first : null);
    }
    // At the start of a word nothing tells a capital, but two codes don't stand for one letter
    for (const { code, sign } of found) {
        if (letters.get(code)) continue;
        const [first, last] = [CUT_LETTERS[sign][0], smallOf(sign)];
        letters.set(code, isTaken(last) ? first : isTaken(first) ? last : '\uFFFD');
    }
    const repaired = [];
    font.repaired = font.repaired || new Map();
    for (const [code, letter] of letters) {
        // Pages before this one had too little to tell
        if (font.codes.get(code).drawn && font.repaired.get(code) !== letter) font.isLate = true;
        font.repaired.set(code, letter);
    }
    for (const char of candidates) {
        const letter = letters.get(char.code);
        if (!letter) continue;
        Object.assign(char, { text: letter, unread: letter === '\uFFFD', isRepaired: true });
        if (!char.unread) repaired.push(`${signs.get(char.code).replace(/[\0-\x20]/, '?')} → ${letter}`);
    }
    return repaired;
}

/**
 * The codes of a font whose character is only the code's own number, not what the PDF says
 * @param {Object} font - See PdfPageInterpreter.fontNamed and learnLetters; font.codes holds every code
 *   seen so far
 * @param {Array<Array<Object>>} words - The page's words (see drawnWords)
 * @returns {{codes: Set<number>, isAll: boolean}} isAll: nothing says which letters the font has
 */
function unidentifiedCodes(font, words) {
    const entries = [...font.codes].map(([code, entry]) => ({ code, ...entry }));
    // A letter's number can be its own code by chance: the font's map says so then
    const raw = entries.filter(entry => entry.raw && !(font.isNumbered && font.map.has(entry.code)));
    const found = (codes, isAll = false) => ({ codes: new Set(codes.map(entry => entry.code)), isAll });
    if (raw.length === 0) return found([]);
    if (font.isUnnamed) return found(raw, true);
    // An encoding can name what the map leaves out
    if (font.isNumbered && (font.composite || !font.hasEncoding)) return found(raw);
    // Codes that would be common characters if they were Unicode, but stand for others
    const renumbered = entries.filter(entry => !entry.raw && entry.code < 0x250 && !/^[\s\0-\x1F\xAD-]*$/.test(entry.text)).length;
    if (renumbered <= (font.composite ? raw.length / 2 : raw.length)) {
        const isRead = font.composite ? renumbered > 0 && raw.length < 3 || isUnicodeCoded(font, raw, words) : !isGarbled(font, raw, words);
        return isRead ? found([]) : found(raw, true);
    }

    const mapped = new Set(entries.filter(entry => !entry.raw).map(entry => entry.text));
    // Most fonts' digits are all of one width, and there another width shows it isn't a digit
    const digits = entries.filter(entry => !entry.raw && /^\d$/.test(entry.text)).map(({ width }) => width);
    const digitWidth = digits.length > 1 && most(digits) - least(digits) <= 0.005 ? digits[0] : undefined;
    const seen = new Map(raw.map(entry => [entry.code, { good: 0, bad: 0 }]));
    for (const word of words) {
        word.forEach((char, i) => {
            if (char.font !== font || char.isGiven || !seen.has(char.code)) return;
            seen.get(char.code)[isMisplaced(char.text, word[i - 1], word[i + 1]) ? 'bad' : 'good']++;
        });
    }
    // Now and then a letter's number is its own code: such a letter fits its words
    return found(raw.filter(({ code, text, width }) => code >= 0x80 || code <= 0x20 || mapped.has(text) || width === 0 ||
        (/\d/.test(text) && digitWidth !== undefined && Math.abs(digitWidth - width) > 0.005) ||
        (seen.get(code).bad > 0 && seen.get(code).bad >= seen.get(code).good)));
}

/** Whether an ASCII character can't be what stands where it does in a word: "sa2ın", "taNık", "%edel" */
function isMisplaced(text, before, after) {
    const [previous, next] = [before, after].map(char => (char && !char.unread ? char.text : ''));
    if ([previous, next].some(other => RIGHT_TO_LEFT.test(other))) return !/[\d\s.,:;()[\]"'/!-]/.test(text);
    if (/\p{Lu}/u.test(text)) return /\p{Ll}/u.test(previous);
    if (/\p{Ll}/u.test(text)) return /\p{Lu}/u.test(previous) && /\p{Lu}/u.test(next);
    const [follows, leads] = [/\p{L}/u.test(previous), /\p{L}/u.test(next)];
    if (/['./&()-]/.test(text)) return false;
    return /[,:;!?"[\]]/.test(text) ? follows && leads : follows || leads;
}

/**
 * Whether a font that maps none of its codes uses Unicode for them, as some producers do, rather
 * than numbers of its own: its space is a space, its digits are alike and its words can be read
 */
function isUnicodeCoded(font, entries, words) {
    if (entries.some(({ code }) => code < 0x20 && code !== 0x09 && code !== 0x0A && code !== 0x0D)) return false;
    if (entries.some(({ code, width }) => code === 0x20 && isSpaceWide(width))) return true;
    const digits = entries.filter(({ text }) => /^\d$/.test(text)).map(({ width }) => width);
    if (digits.length > 1 && Math.max(...digits) - Math.min(...digits) > 0.005) return false;
    const { letters, readable } = readableLetters(font, words);
    return readable > letters * 0.6;
}

/**
 * Whether a font of single bytes numbers its letters as it likes and doesn't say so. Such a font
 * should give an encoding, and those that don't mostly use the usual one, so only a good deal of
 * text without a space or a word in it, and full of signs (the codes from 0x21 on), is taken for one.
 */
function isGarbled(font, entries, words) {
    if (font.symbol || font.isType3 || entries.some(({ code }) => code === 0x20)) return false;
    const { letters, readable } = readableLetters(font, words);
    if (entries.length <= 12 || letters <= 30 || readable >= letters * 0.1) return false;
    const signs = words.filter(([first]) => first.font === font).flatMap(word => word.filter(({ text }) => /^["#$%&*+<=>@\\^_`{|}~]$/.test(text)));
    return signs.length > letters * 0.2;
}

/** How many letters a font's words have, and how many of them are in words that can be read */
function readableLetters(font, words) {
    let [letters, readable] = [0, 0];
    for (const word of words) {
        if (word[0].font !== font) continue;
        const text = word.map(char => char.text).join('');
        letters += text.length;
        const isWord = /^["'(\u2018\u201C]*(?:\p{Lu}?\p{Ll}+|\p{Lu}+)(?:['\u2019-]\p{L}+)?["'):;.,!?\u2019\u201D]*$/u.test(text) &&
            (/[aeıioöuüâîûAEIİOÖUÜÂÎÛ]/.test(text) || /[^\0-\u024F]/.test(text));
        if (isWord || /^[\d.,:/()-]+$|^(?:\p{Lu}\.)+$/u.test(text)) readable += text.length;
    }
    return { letters, readable };
}

/**
 * Whether a Type 3 font's glyphs are bars: each two or more upright rectangles of one height,
 * and nothing else. That is a barcode, whatever characters it stands for.
 */
function drawsBars(library, font) {
    const { charProcOperatorList: drawn } = font;
    const glyphs = drawn && typeof drawn.values === 'function' ? [...drawn.values()] : [];
    const { OPS } = library;
    return glyphs.length > 1 && glyphs.every(({ fnArray, argsArray }) => {
        const heights = [];
        for (let i = 0; i < fnArray.length; i++) {
            if ([OPS.showText, OPS.paintImageXObject, OPS.paintInlineImageXObject, OPS.paintImageMaskXObject].includes(fnArray[i])) return false;
            if (fnArray[i] !== OPS.constructPath) continue;
            const [, [path] = []] = argsArray[i];
            if (!path || typeof path.length !== 'number') return false;
            for (let k = 0, points = []; k <= path.length;) {
                const operator = path[k];
                if (points.length > 0 && (k === path.length || operator === 0)) {
                    const box = boxAround(points);
                    if (points.length < 4 || points.length > 5 || !points.every(([x, y]) => [box.x0, box.x1].includes(x) && [box.y0, box.y1].includes(y)) ||
                        boxWidth(box) * 2 > boxHeight(box)) return false;
                    heights.push(boxHeight(box));
                    points = [];
                }
                if (operator === 0 || operator === 1) points.push([path[k + 1], path[k + 2]]);
                else if (operator !== undefined && operator !== 4) return false;
                k += operator === 0 || operator === 1 ? 3 : 1;
            }
        }
        return heights.length > 1 && Math.max(...heights) - Math.min(...heights) <= Math.max(...heights) * 0.02;
    });
}

/**
 * A path's pieces, each drawn without lifting the pen
 * @param {ArrayLike<number>} data - pdf.js's path: each operator's code, then its coordinates
 * @param {Array<number>} matrix - Where it is on the page
 * @returns {Array<Object>} points: its corners and the control points of its curves; outline: points
 *   along it, curves followed in short steps; curved; closed
 */
function readSubpaths(data, matrix) {
    const subpaths = [];
    let current = null;
    for (let i = 0; i < data.length;) {
        const operator = data[i++];
        if (operator === 0) {
            const start = mapPoint(matrix, data[i], data[i + 1]);
            current = { points: [start], outline: [start], curved: false, closed: false };
            subpaths.push(current);
            i += 2;
        } else if (operator === 1) {
            if (current) {
                const point = mapPoint(matrix, data[i], data[i + 1]);
                current.points.push(point);
                current.outline.push(point);
            }
            i += 2;
        } else if (operator === 2 || operator === 3) {
            const count = operator === 2 ? 6 : 4;
            if (current) {
                const from = current.outline[current.outline.length - 1];
                const through = [];
                for (let k = 0; k < count; k += 2) through.push(mapPoint(matrix, data[i + k], data[i + k + 1]));
                current.points.push(...through);
                for (let step = 1; step <= 6; step++) current.outline.push(curvePoint([from, ...through], step / 6));
                current.curved = true;
                current.isBent = current.isBent || !isUprightLine([from, ...through]);
            }
            i += count;
        } else if (operator === 4) {
            if (current) current.closed = true;
        } else {
            break;
        }
    }
    // Some programs draw a border's sides with curves that are straight, or have no length at its square corners
    for (const subpath of subpaths) {
        if (!subpath.curved || subpath.isBent) continue;
        const corners = subpath.outline.filter((point, i) => i === 0 || Math.hypot(point[0] - subpath.outline[i - 1][0], point[1] - subpath.outline[i - 1][1]) > 0.01);
        if (corners.length < 2) continue;
        const ends = corners.filter((point, i) => i === 0 || i === corners.length - 1 || !isUprightLine([corners[i - 1], point, corners[i + 1]]));
        Object.assign(subpath, { points: ends, outline: ends, curved: false });
    }
    return subpaths;
}

/** Whether points lie on one line across or down the page, in order */
function isUprightLine(points) {
    return [0, 1].some(axis => points.every(point => Math.abs(point[axis] - points[0][axis]) < 0.01) &&
        [1, -1].some(step => points.slice(1).every((point, i) => (point[1 - axis] - points[i][1 - axis]) * step > -0.01)));
}

/** The point some way (0 to 1) along a Bézier curve */
function curvePoint(points, at) {
    let left = points;
    while (left.length > 1) left = left.slice(1).map(([x, y], i) => [left[i][0] + (x - left[i][0]) * at, left[i][1] + (y - left[i][1]) * at]);
    return left[0];
}

/** Whether an outline is a rectangle standing upright, which fills its box */
function isUprightRectangle(outline) {
    const { x0, y0, x1, y1 } = boxAround(outline);
    const isNear = (a, b) => Math.abs(a - b) <= RULE_SLANT;
    return outline.length >= 4 && outline.length <= 6 && outline.every(([x, y], i) => {
        const [nextX, nextY] = outline[(i + 1) % outline.length];
        return (isNear(x, x0) || isNear(x, x1)) && (isNear(y, y0) || isNear(y, y1)) && (isNear(x, nextX) || isNear(y, nextY));
    });
}

/**
 * The boxes of outlines that are all upright rectangles apart from each other, as thick as a bar if
 * there are more than one: a table's thin lines, drawn together, aren't. None for other shapes.
 */
function separateRectangles(outlines) {
    if (outlines.length > 1000 || !outlines.every(outline => isUprightRectangle(outline))) return [];
    const boxes = outlines.map(boxAround);
    if (boxes.length === 1) return boxes;
    if (boxes.some(box => Math.min(boxWidth(box), boxHeight(box)) <= MAX_RULE_THICKNESS)) return [];
    boxes.sort((a, b) => a.x0 - b.x0);
    const isApart = (box, i) => {
        for (let k = i + 1; k < boxes.length && boxes[k].x0 < box.x1 - 0.1; k++) {
            if (Math.min(box.y1, boxes[k].y1) - Math.max(box.y0, boxes[k].y0) > 0.1) return false;
        }
        return true;
    };
    return boxes.every(isApart) ? boxes : [];
}

/** Whether a point is inside the area some closed outlines enclose together */
function isInside(outlines, evenOdd, x, y) {
    let winding = 0;
    let crossings = 0;
    for (const outline of outlines) {
        for (let i = 0; i < outline.length; i++) {
            const [ax, ay] = outline[i];
            const [bx, by] = outline[(i + 1) % outline.length];
            if ((ay > y) === (by > y) || x >= ax + (y - ay) / (by - ay) * (bx - ax)) continue;
            winding += by > ay ? 1 : -1;
            crossings++;
        }
    }
    return evenOdd ? crossings % 2 === 1 : winding !== 0;
}

// How a line ends (PDF 32000-1, 8.4.3.3): at its last point, half a circle past it, or half its width past it
const [BUTT_CAP, ROUND_CAP] = [0, 1];

/** Whether a point is within some distance of the lines of some subpaths, whose ends are as `cap` says */
function isOnOutline(subpaths, distance, x, y, cap = ROUND_CAP) {
    return subpaths.some(({ outline, closed }) => outline.some(([ax, ay], i) => {
        const next = outline[i + 1] || (closed ? outline[0] : null);
        if (!next) return outline.length === 1 && Math.hypot(x - ax, y - ay) <= distance;
        const [dx, dy] = [next[0] - ax, next[1] - ay];
        const length = Math.hypot(dx, dy);
        const at = ((x - ax) * dx + (y - ay) * dy) / (length * length || 1);
        // Between two of its lines there is no end, but a corner
        const isFree = !closed && cap !== ROUND_CAP && length > 0 && ((i === 0 && at < 0) || (i === outline.length - 2 && at > 1));
        if (isFree && (cap === BUTT_CAP || (at < 0 ? -at : at - 1) * length > distance)) return false;
        const along = isFree ? at : Math.max(0, Math.min(1, at));
        return Math.hypot(x - ax - along * dx, y - ay - along * dy) <= distance;
    }));
}

/** The box around some lines painted as wide as twice `half`, up to where their ends are */
function strokeBox(subpaths, half, cap) {
    return boxAround(subpaths.flatMap(({ outline, closed }) => outline.flatMap(([ax, ay], i) => {
        const next = outline[i + 1] || (closed ? outline[0] : null);
        const isCorner = closed || (i > 0 && i < outline.length - 1);
        const around = isCorner || !next || cap === ROUND_CAP ? [[ax - half, ay - half], [ax + half, ay + half]] : [];
        if (!next) return cap === ROUND_CAP || closed || outline.length === 1 ? around : [];
        const length = Math.hypot(next[0] - ax, next[1] - ay) || 1;
        const [dx, dy] = [(next[0] - ax) / length * half, (next[1] - ay) / length * half];
        const past = cap === BUTT_CAP ? 0 : 1;
        const from = [ax - (i === 0 && !closed ? past * dx : 0), ay - (i === 0 && !closed ? past * dy : 0)];
        const isLast = i === outline.length - 2 && !closed;
        const to = [next[0] + (isLast ? past * dx : 0), next[1] + (isLast ? past * dy : 0)];
        return [...around, ...[from, to].flatMap(([x, y]) => [[x - dy, y + dx], [x + dy, y - dx]])];
    })));
}

/**
 * The colors of a gradient along a line or between two circles, by the place on the page
 * @param {?Array} shading - pdf.js's description of it
 * @param {Array<number>} matrix - From its own coordinates to the page's
 * @returns {?function(number, number): ?string} Gives a color, or null where it isn't known; null for other gradients
 */
function gradientColors(shading, matrix) {
    const [name, kind, , stops, [x0, y0] = [], [x1, y1] = [], r0, r1] = Array.isArray(shading) ? shading : [];
    const determinant = matrix[0] * matrix[3] - matrix[1] * matrix[2];
    if (name !== 'RadialAxial' || !stops || stops.length < 2 || !determinant) return null;
    const [dx, dy, dr] = [x1 - x0, y1 - y0, r1 - r0];
    /** How far along a point is, from 0 at the start to 1 at the end */
    const placeOf = (x, y) => {
        if (kind === 'axial') return dx || dy ? (x * dx + y * dy) / (dx * dx + dy * dy) : null;
        const [a, b, c] = [dx * dx + dy * dy - dr * dr, x * dx + y * dy + r0 * dr, x * x + y * y - r0 * r0];
        const root = b * b - a * c;
        const places = Math.abs(a) < 1e-9 ? [c / (2 * b)] : root < 0 ? [] : [(b + Math.sqrt(root)) / a, (b - Math.sqrt(root)) / a];
        // The later circle lies over the earlier ones
        const painted = places.filter(at => Number.isFinite(at) && r0 + at * dr >= 0);
        return painted.length > 0 ? Math.max(...painted) : null;
    };
    return (px, py) => {
        const [ox, oy] = [px - matrix[4], py - matrix[5]];
        const at = placeOf((ox * matrix[3] - oy * matrix[2]) / determinant - x0, (oy * matrix[0] - ox * matrix[1]) / determinant - y0);
        // One that ends has a stop of its own there, for what is past it
        if (at === null || (at < 0 && stops[1][0] < 1e-4) || (at > 1 && stops[stops.length - 2][0] > 1 - 1e-4)) return null;
        const next = Math.max(1, stops.findIndex(([offset]) => offset >= at) === -1 ? stops.length - 1 : stops.findIndex(([offset]) => offset >= at));
        const [[from, start], [to, end]] = [stops[next - 1], stops[next]];
        return pdfColor(start) && pdfColor(end) ? blendColor(pdfColor(end), Math.max(0, Math.min(1, (at - from) / (to - from || 1))), pdfColor(start)) : null;
    };
}

/** A color painted at an opacity over another, white paper unless given */
function blendColor(color, alpha, under = '#FFFFFF') {
    if (color === null || alpha >= 1) return color;
    const mixed = [1, 3, 5].map(i => Math.round(parseInt(color.substring(i, i + 2), 16) * alpha + parseInt(under.substring(i, i + 2), 16) * (1 - alpha)));
    return `#${mixed.map(value => value.toString(16).padStart(2, '0')).join('').toUpperCase()}`;
}

// The part of its width and of the letter size a character typed as a solid block fills, as
// [left, bottom, right, top]. Fonts differ a little; that much is filled in all of them
const BLOCKS = {
    '█': [0, -0.2, 1, 0.8], '▀': [0, 0.35, 1, 0.8], '▄': [0, -0.2, 1, 0.3], '▌': [0, -0.2, 0.5, 0.8], '▐': [0.5, -0.2, 1, 0.8],
    '■': [0.1, 0.02, 0.9, 0.5], '⬛': [0.1, 0, 0.9, 0.7]
};

/**
 * How high the letters of a font that draws them itself (Type 3) are, by the size they are set in. With a
 * thousand units or two to the em, as other fonts have, the size is the letters' own. Programs that write a
 * PDF again (Ghostscript) can scale such a font ten times up and its size as much down. At another scale (a
 * bitmap font's) only the box around its letters tells.
 * @returns {{height: number, isBoxed: boolean}} isBoxed: it is that box's
 */
function type3Height([, , , scale], box) {
    const units = Math.abs(scale);
    const isTenfold = value => Math.abs(value / 10 ** Math.round(Math.log10(value)) - 1) < 0.01;
    const tall = box ? Math.abs(box[3] - box[1]) * units : 0;
    if (isTenfold(units * 2048)) return { height: 10 ** Math.round(Math.log10(units * 2048)), isBoxed: false };
    // A bitmap's pixels can be counted in hundredths too, and are then much smaller than that
    if (isTenfold(units * 1000) && (units <= 1 / 200 || tall > units * 1000 * 0.4)) return { height: 10 ** Math.round(Math.log10(units * 1000)), isBoxed: false };
    return { height: units > 1 / 200 && tall ? tall : 1, isBoxed: true };
}

/** Whether a rectangle drawn as a letter is about as high as one, and no upright stroke */
function isBlockShaped([x0, y0, x1, y1], matrix) {
    const [width, height] = [Math.abs((x1 - x0) * matrix[0]), Math.abs((y1 - y0) * matrix[3])];
    return height > 0.6 && height < 2 && width > height * 0.4;
}

// How a pattern's tile fills its area, by its operators: see PdfPageInterpreter.tile
const TILES = new WeakMap();

/**
 * How much of a box a transparency mask lets through
 * @param {Object} mask - What it is painted with, see PdfPageInterpreter.beginGroup
 * @returns {?number} 0 for nothing, 1 for all, or null where it isn't certain
 */
function shownThroughMask({ paints, letters, ground }, box) {
    if (ground === null || letters.some(letter => boxesTouch({ ...letter, y0: letter.y - letter.size, y1: letter.y + letter.size * 0.3 }, box))) return null;
    let isPartly = false;
    for (let i = paints.length - 1; i >= 0; i--) {
        const { isLight, isDark, isPlain } = paints[i];
        if (!boxesTouch(paints[i], box, 0.5)) continue;
        if (isPlain && isWithin(box, growBox(paints[i], 0.5))) {
            if (isDark) return isPartly ? null : 0;
            return isLight && !isPartly ? 1 : null;
        }
        isPartly = isPartly || !isDark;
    }
    return isPartly ? null : ground > 245 ? 1 : ground < 8 ? 0 : null;
}

/**
 * Follows a page's drawing operators, keeping what is drawn where. Everything is in points from
 * the page's top left corner, x to the right and y down.
 */
class PdfPageInterpreter {
    /**
     * @param {Object} library - pdf.js
     * @param {Object} objects - { get(id) }: the page's fonts
     * @param {Object} viewport - The page's viewport at scale 1
     * @param {Map<string, Object>} fonts - Fonts described so far, by pdf.js's name for them
     * @param {?Object} layers - The document's optional content (layers), or null
     * @param {Array<number>} [base] - The matrix the page is read with, if not the viewport's
     * @param {Set<string>} icons - The annotations that only show a remark's icon, which isn't read
     * @param {Map<string, number>} pens - How wide some annotations' lines are, see readPdfAnnotations
     */
    constructor(library, objects, viewport, fonts, layers, base = viewport.transform, icons = new Set(), pens = new Map()) {
        this.icons = icons;
        this.pens = pens;
        this.library = library;
        this.objects = objects;
        this.fonts = fonts;
        this.layers = layers;
        this.base = Array.from(base);
        this.pageBox = { x0: 0, y0: 0, x1: viewport.width, y1: viewport.height };
        this.names = new Map(Object.entries(library.OPS).map(([name, code]) => [code, name]));

        // Everything below has `order`, its place in the order the page is painted in: what is painted
        // later lies over what was painted before
        this.order = 0;
        this.chars = [];    // Letters, in drawing order
        this.invisible = 0; // Letters drawn invisibly: the text layer of a scan read by OCR
        this.rules = [];    // Horizontal and vertical lines
        this.dots = [];     // Pieces of lines under a point long, which dotted borders are drawn as
        this.fills = [];    // Filled rectangles
        this.whites = [];   // Those in white, which part the text on them from what is under them
        this.backdrops = []; // Areas filled with a gradient or a pattern
        this.images = [];   // Pictures' boxes
        this.drawings = []; // Curves' and slanted lines' boxes
        this.covers = [];   // What hides what was painted before it: see addCover
        this.unclear = [];  // What is painted in colors that can't be told: see there too
        this.shapes = [];   // Small painted shapes, which check boxes are made of
        this.absent = [];   // The places of pictures pdf.js left out, as the file doesn't have them
        this.shows = 0;     // How many pieces of text were drawn, for `show`
        this.given = null;  // The text the file gives for what is drawn now, see givenTexts
        this.scope = '';    // The annotation being drawn, '' for the page itself
        this.paths = 0;     // How many paths were drawn in it: see pathKey
        this.texts = 0;     // The same for its pieces of text: see blocks
        this.blocks = [];   // Letters that are solid blocks: { char, key, box, points, color, isAlone }
        this.drawn = 0;     // How many letters were drawn, for a letter's `order`
        this.repeated = []; // Text repeated all over an area: the letters of each, once
        this.masked = [];   // Letters a transparency mask hides altogether
        this.faded = 0;     // Letters one may fade or hide: how much isn't certain
        this.veils = [];    // Patterns with gaps that cover most of an area
        this.cut = [];      // Letters outside the area text is clipped to, as at the edge of a table's cell
        this.drawnIn = new Set(); // The annotations that have text
        this.missing = 0;   // Pieces of text that show on the page but can't be read or drawn at all

        this.stack = [];
        this.hiddenDepth = 0;
        this.groupStack = [];
        this.maskStack = [];  // The letters of the transparency masks being drawn
        this.maskLetters = []; // Those of the last one drawn, which SMask then puts to use
        this.maskPaints = []; // What those masks are painted with, see paintMask
        this.lastMask = null;
        this.contentStack = [];
        this.resetState();
    }

    resetState() {
        this.state = {
            ctm: this.base, clip: this.pageBox, clipShapes: [], fill: '#000000', stroke: '#000000', lineWidth: 1, lineCap: BUTT_CAP, dash: null,
            alpha: 1, strokeAlpha: 1, blend: 'source-over', masked: false,
            // The transparency of the groups this is drawn in, which they are painted with as a whole
            group: { alpha: 1, blend: 'source-over', masked: false, masks: [] },
            // What a fill shows only through: a mask's letters (null without a mask), the letters clipped
            // to; and the operators of a pattern with text in it
            mask: null, softMask: null, clipLetters: [], pattern: null, tile: null, strokeTile: null, shading: null,
            font: null, fontSize: 0, direction: 1, charSpacing: 0, wordSpacing: 0, hScale: 1, leading: 0, rise: 0, mode: 0,
            textMatrix: [1, 0, 0, 1, 0, 0], x: 0, y: 0, lineX: 0, lineY: 0
        };
        this.pendingClip = null;
    }

    /**
     * @param {{fnArray: Array<number>, argsArray: Array}} operators - See getOperatorList in pdf.js
     * @param {?Map<number, Object>} [given] - See givenTexts
     */
    run({ fnArray, argsArray }, given = null) {
        for (const text of given ? given.values() : []) text.drawn = 0;
        for (let i = 0; i < fnArray.length; i++) {
            const name = this.names.get(fnArray[i]);
            this.order = i;
            this.given = given && given.get(i) || null;
            if (typeof this[name] === 'function' && PDF_OPERATORS.has(name)) this[name](...(argsArray[i] || []));
            if (name === 'transform' && this.names.get(fnArray[i - 1]) === 'save' && this.names.get(fnArray[i + 1]) === 'restore') this.addMissing();
        }
    }

    /** A place set up for a picture where none is drawn: pdf.js passes over pictures that aren't in the file */
    addMissing() {
        const box = intersectBoxes(mapBox(this.state.ctm, 0, 0, 1, 1), this.state.clip);
        if (this.visible && Math.min(boxWidth(box), boxHeight(box)) >= MIN_PICTURE_SIDE * 2) this.absent.push({ ...box, order: this.order });
    }

    /** What is painted now is seen through by this much: the fill's (or stroke's) opacity in its groups */
    opacity(isStroke = false) {
        return (isStroke ? this.state.strokeAlpha : this.state.alpha) * this.state.group.alpha;
    }

    /** How much what is painted now in a color hides what is under it: 0 to 1 */
    hiding(color, isStroke = false) {
        const { blend, masked, group, isTiled } = this.state;
        if (masked || group.masked || (color === null && (isStroke ? this.state.strokeTile : isTiled) && !this.tile(isStroke).isWhole)) return 0;
        const modes = [blend, group.blend].filter(mode => mode !== 'source-over');
        if (modes.length === 0) return this.opacity(isStroke);
        // Multiplied with what is under it, only a dark color hides it; a highlight doesn't
        const isDark = color !== null && brightness(color) < 128 && modes.every(mode => mode === 'multiply' || mode === 'darken');
        return isDark ? this.opacity(isStroke) * (1 - brightness(color) / 255) : 0;
    }

    /**
     * How the pattern areas are filled (or lines stroked) with now covers them, seen on a grid of points of one tile
     * @returns {{isWhole: boolean, color: ?string, share: number, isEmpty: boolean}} isWhole: it leaves no gaps;
     *   color: its color, if it has only one; share: how much of the area it covers; isEmpty: it draws nothing
     */
    tile(isStroke = false) {
        const none = { isWhole: false, color: null, share: 0, isEmpty: false };
        const [, color, operators, matrix, bbox, xStep, yStep] = (isStroke ? this.state.strokeTile : this.state.tile) || [];
        if (!operators || !operators.fnArray || operators.fnArray.length > 20000 || !bbox || !xStep || !yStep) return none;
        if (!TILES.has(operators)) TILES.set(operators, new Map());
        const known = TILES.get(operators);
        const key = color ? pdfColor(color) : '';
        if (known.has(key)) return known.get(key);
        known.set(key, none); // A pattern of itself
        const scale = matrix ? Math.hypot(matrix[0], matrix[1]) || 1 : 1;
        const [width, height] = [(bbox[2] - bbox[0]) * scale, (bbox[3] - bbox[1]) * scale];
        const cell = new PdfPageInterpreter(this.library, this.objects, { width, height }, this.fonts, this.layers, [scale, 0, 0, scale, -bbox[0] * scale, -bbox[1] * scale]);
        if (key) cell.state.fill = cell.state.stroke = key;
        cell.run(operators);
        const colors = new Set();
        let count = 0;
        const steps = 16;
        const covers = cell.covers.filter(({ opacity }) => opacity >= OPAQUE);
        const hasPictures = covers.some(({ image }) => image); // Which can be transparent in places
        for (let i = 0; i < steps * steps; i++) {
            const [x, y] = [(i % steps + 0.5) / steps * width, (Math.floor(i / steps) + 0.5) / steps * height];
            const cover = covers.reduce((top, cover) => (x >= cover.x0 && x <= cover.x1 && y >= cover.y0 && y <= cover.y1 && (!cover.contains || cover.contains(x, y)) &&
                cover.clips.every(({ outlines, evenOdd }) => isInside(outlines, evenOdd, x, y)) ? cover : top), null);
            if (!cover) continue;
            count++;
            colors.add(cover.color);
        }
        const isClose = bbox[2] - bbox[0] >= Math.abs(xStep) * 0.99 && bbox[3] - bbox[1] >= Math.abs(yStep) * 0.99;
        const share = count / (steps * steps) * Math.min(1, (bbox[2] - bbox[0]) / Math.abs(xStep)) * Math.min(1, (bbox[3] - bbox[1]) / Math.abs(yStep));
        const found = { isWhole: isClose && !hasPictures && count === steps * steps, color: colors.size === 1 ? [...colors][0] : null, share,
            isEmpty: [cell.covers, cell.unclear, cell.rules, cell.dots, cell.drawings, cell.chars].every(items => items.length === 0) };
        known.set(key, found);
        return found;
    }

    /**
     * The color a thin line is written in: its own, or the one of the pattern it is painted with. A line
     * too thin to show which pattern that is still is one, in black, or in gray for a gradient.
     */
    lineColor(isStroke) {
        const [color, tile] = isStroke ? [this.state.stroke, this.state.strokeTile] : [this.state.fill, this.state.tile];
        if (color !== null) return color;
        if (!tile) return '#808080';
        const { color: own, isEmpty } = this.tile(isStroke);
        return isEmpty ? null : own || '#000000';
    }

    /**
     * What letters are filled with now, or outlined with
     * @returns {{color: ?string, isWhole: boolean, shading: ?Object, shown: number, share: number}} color: null where it
     *   isn't known or there are several; isWhole: it is all they are painted with, without the gaps of a
     *   pattern; shading: the gradient, see addCover; shown: their opacity, 0 for a pattern that draws
     *   nothing; share: how much of them is painted
     */
    ink(isStroke = false) {
        const [color, tile] = isStroke ? [this.state.stroke, this.state.strokeTile] : [this.state.fill, this.state.tile];
        const shown = this.opacity(isStroke);
        if (color !== null) return { color, isWhole: true, shading: null, shown, share: 1 };
        if (!tile) return { color: null, isWhole: true, shading: isStroke ? null : this.state.shading, shown, share: 1 };
        const pattern = this.tile(isStroke);
        const isKnown = pattern.isWhole || pattern.share > 0;
        return { color: pattern.color, isWhole: pattern.isWhole, shading: null, shown: pattern.isEmpty ? 0 : shown, share: isKnown ? pattern.share : 1 };
    }

    /** Whether what is painted now in a color hides what is under it by itself */
    hides(color, isStroke = false) { return this.hiding(color, isStroke) >= OPAQUE; }

    /** A path's name, the same whenever the page is drawn: see renderPdfRegion */
    pathKey() { return `${this.scope}#${this.paths}`; }

    /**
     * Keep what is painted now as something that hides what is under it. One that only dims it is
     * kept too: a marker drawn over a name again and again hides it in the end.
     * @param {Object} cover - { x0, y0, x1, y1 } with contains(x, y), for a shape that doesn't fill
     *   its box, isThin, for a line, and image, for a picture that may be transparent in places
     *   glyph, a letter typed to cover others; paint, its ink where that isn't its color on white;
     *   shading, the gradient it is painted with, by pdf.js's name for it, see readShadings
     * @param {number} opacity - See hiding. What hides nothing, seen through a mask or mixed with what
     *   is under it, is only noted: letters on it can stand on any color
     */
    addCover(cover, color, opacity) {
        // One seen only through letters hides no more than they do
        if (this.state.clipLetters.length > 0) return;
        const box = intersectBoxes(cover, this.state.clip);
        if (boxWidth(box) <= 0 || boxHeight(box) <= 0) return;
        if (opacity < 0.05) this.unclear.push({ ...box, order: this.order });
        else this.covers.push({ paint: color, ...cover, ...box, color, opacity, order: this.order, clips: this.state.clipShapes });
    }

    /** Whether what is drawn now shows: not in a hidden layer, nor part of a transparency mask */
    get visible() {
        return this.hiddenDepth === 0 && this.contentStack.every(Boolean);
    }

    save() { this.stack.push({ ...this.state }); }
    restore() { if (this.stack.length > 0) this.state = this.stack.pop(); }
    transform(...m) { this.state.ctm = multiplyMatrix(this.state.ctm, m); }

    paintFormXObjectBegin(matrix, bbox) {
        this.save();
        if (matrix) this.transform(...matrix);
        if (bbox) this.state.clip = intersectBoxes(this.state.clip, mapBox(this.state.ctm, ...bbox));
    }
    paintFormXObjectEnd() { this.restore(); }

    beginGroup(group) {
        this.save();
        // What a group holds is drawn on its own first, then all of it with the opacity set outside
        const { group: outer, blend, masked } = this.state;
        this.state.group = {
            alpha: this.opacity(), masked: outer.masked || masked, blend: blend === 'source-over' ? outer.blend : blend,
            masks: masked && this.state.softMask ? [...outer.masks, this.state.softMask] : outer.masks
        };
        Object.assign(this.state, { alpha: 1, strokeAlpha: 1, blend: 'source-over', masked: false, softMask: null });
        const mask = Boolean(group && group.smask);
        this.groupStack.push(mask);
        if (mask) {
            this.hiddenDepth++;
            // One made of brightness starts out black, unless it says otherwise
            const { subtype, backdrop, transferMap } = group.smask;
            const isAlpha = subtype === 'Alpha';
            const ground = isAlpha || !backdrop ? 0 : typeof backdrop === 'string' ? brightness(backdrop) : null;
            // What each brightness counts as, where the mask changes it
            const levelOf = value => (transferMap ? transferMap[Math.round(value)] : value);
            this.maskStack.push([]);
            this.maskPaints.push({ paints: [], letters: [], isAlpha, levelOf, ground: ground === null ? null : levelOf(ground) });
            this.state.group = { alpha: 1, blend: 'source-over', masked: false, masks: [] };
        }
    }
    endGroup() {
        if (this.groupStack.pop()) {
            this.hiddenDepth--;
            this.maskLetters = this.maskStack.pop();
            this.lastMask = { ...this.maskPaints.pop(), letters: this.maskLetters };
        }
        this.restore();
    }

    /**
     * Keep what is painted into a transparency mask: it shows, or hides, what is drawn through it
     * @param {?string} color - Null for a picture or a gradient
     * @param {boolean} isPlain - Whether it fills the box
     */
    paintMask(box, color, isPlain) {
        const mask = this.maskPaints[this.maskPaints.length - 1];
        const opacity = this.opacity();
        const shown = intersectBoxes(box, this.state.clip);
        if (!mask || opacity === 0 || boxWidth(shown) <= 0 || boxHeight(shown) <= 0) return;
        const isSolid = opacity >= 0.95 && this.state.blend === 'source-over' && !this.state.masked && this.state.clipShapes.length === 0;
        const level = isSolid && color !== null ? mask.levelOf(mask.isAlpha ? 255 : brightness(color)) : null;
        mask.paints.push({
            ...shown, isPlain: isPlain && isSolid, isLight: level !== null && level > 245, isDark: level !== null && level < 8
        });
    }

    beginMarkedContent() { this.contentStack.push(true); }
    beginMarkedContentProps(tag, properties) {
        let shown = true;
        if (tag === 'OC' && this.layers && properties) {
            try {
                shown = this.layers.isVisible(properties);
            } catch (error) {
                shown = true;
            }
        }
        this.contentStack.push(shown);
    }
    endMarkedContent() { this.contentStack.pop(); }

    beginAnnotation(id, rect, transform, matrix) {
        // Each starts over from the page's own state, as in pdf.js
        this.stack = [];
        this.resetState();
        this.scope = String(id);
        this.paths = this.texts = 0;
        this.contentStack.push(!this.icons.has(this.scope));
        // (Its rectangle can be as narrow as the line's middle)
        if (rect) this.state.clip = intersectBoxes(this.pageBox, growBox(mapBox(this.state.ctm, ...rect), (this.pens.get(this.scope) || 0) / 2));
        if (transform) this.transform(...transform);
        if (matrix) this.transform(...matrix);
    }
    endAnnotation() {
        this.contentStack.pop();
        this.stack = [];
        this.resetState();
    }

    setLineWidth(width) { this.state.lineWidth = this.pens.get(this.scope) || width; }
    setLineCap(cap) { this.state.lineCap = cap; }
    setDash(lengths) { this.state.dash = lengths && lengths.length > 0 && lengths.some(length => length > 0) ? Array.from(lengths) : null; }
    setFillRGBColor(color) {
        this.state.fill = pdfColor(color);
        this.state.pattern = null;
    }
    setStrokeRGBColor(color) {
        this.state.stroke = pdfColor(color);
        this.state.strokeTile = null;
    }
    setFillColorN(...pattern) {
        this.state.fill = null;
        // Whether a tile leaves gaps isn't known
        this.state.isTiled = pattern[0] === 'TilingPattern';
        this.state.tile = this.state.isTiled ? pattern : null;
        this.state.shading = pattern[0] === 'Shading' ? { id: pattern[1], matrix: pattern[2] ? multiplyMatrix(this.base, pattern[2]) : this.base } : null;
        const operators = this.state.isTiled && pattern[2];
        this.state.pattern = operators && operators.fnArray && operators.fnArray.includes(this.library.OPS.showText) ? pattern : null;
    }
    setStrokeColorN(...pattern) {
        this.state.stroke = null;
        this.state.strokeTile = pattern[0] === 'TilingPattern' ? pattern : null;
    }
    setGState(entries) {
        for (const [key, value] of entries) {
            if (key === 'LW') this.setLineWidth(value);
            else if (key === 'LC') this.setLineCap(value);
            else if (key === 'D') this.setDash(value[0]);
            else if (key === 'ca') this.state.alpha = value;
            else if (key === 'CA') this.state.strokeAlpha = value;
            else if (key === 'BM') this.state.blend = value;
            else if (key === 'SMask') Object.assign(this.state, { masked: Boolean(value), mask: value ? this.maskLetters : null, softMask: value ? this.lastMask : null });
            else if (key === 'Font') this.setFont(value[0], value[1]);
        }
    }

    beginText() {
        this.setTextMatrix([1, 0, 0, 1, 0, 0]);
    }
    setCharSpacing(spacing) { this.state.charSpacing = spacing; }
    setWordSpacing(spacing) { this.state.wordSpacing = spacing; }
    setHScale(scale) { this.state.hScale = scale / 100; }
    setLeading(leading) { this.state.leading = -leading; }
    setTextRise(rise) { this.state.rise = rise; }
    setTextRenderingMode(mode) { this.state.mode = mode; }
    setFont(id, size) {
        this.state.font = this.fontNamed(id);
        this.state.fontSize = Math.abs(size);
        this.state.direction = size < 0 ? -1 : 1;
    }
    moveText(x, y) {
        const state = this.state;
        state.x = state.lineX += x;
        state.y = state.lineY += y;
    }
    setLeadingMoveText(x, y) {
        this.setLeading(-y);
        this.moveText(x, y);
    }
    setTextMatrix(...args) {
        const state = this.state;
        state.textMatrix = args.length === 1 ? Array.from(args[0]) : args;
        state.x = state.lineX = 0;
        state.y = state.lineY = 0;
    }
    nextLine() { this.moveText(0, this.state.leading); }

    /** A font's description, with what the page needs of pdf.js's own object */
    fontNamed(id) {
        if (!this.fonts.has(id)) {
            let font = null;
            try {
                font = this.objects.get(id);
            } catch (error) {
                // A font pdf.js couldn't load
            }
            const matrix = (font && font.fontMatrix) || [0.001, 0, 0, 0.001, 0, 0];
            const { height, isBoxed } = font && font.isType3Font ? type3Height(matrix, font.bbox) : { height: 1, isBoxed: false };
            const description = describePdfFont(font);
            this.fonts.set(id, {
                id, ...description, matrix, height, isBoxed, vertical: Boolean(font && font.vertical), composite: Boolean(font && font.composite), isType3: Boolean(font && font.isType3Font),
                // pdf.js gives a message instead of a font it can't use, and no letters for its text
                embedded: Boolean(font && font.data),
                failed: !font || typeof font !== 'object',
                barcode: Boolean(font && ((font.data && BARCODE_FONT.test(description.name.toLowerCase().replace(/[\s_-]/g, ''))) ||
                    (font.isType3Font && drawsBars(this.library, font)))),
                key: `${font && font.composite ? 'composite' : 'simple'} ${(font && font.name) || ''}`, // As PdfFile.fonts has it
                solidBox: this.solidGlyphs(font),
                isEmpty: this.emptyGlyphs(font),
                codes: new Map() // Every code drawn: { text, raw, width, unread }, see markUnidentified
            });
        }
        return this.fonts.get(id);
    }

    /** Gives the box a glyph of a font that draws its letters itself (Type 3) fills, if it is one plain rectangle, else null */
    solidGlyphs(font) {
        const drawn = font && font.isType3Font ? font.charProcOperatorList : null;
        const boxes = new Map();
        return ({ operatorListId: id }) => {
            if (!drawn || !id) return null;
            if (!boxes.has(id)) {
                boxes.set(id, null);
                const operators = typeof drawn.get === 'function' ? drawn.get(id) : drawn[id];
                if (operators && operators.fnArray && operators.fnArray.length < 30) {
                    const glyph = new PdfPageInterpreter(this.library, this.objects, { width: 1e6, height: 1e6 }, this.fonts, this.layers, [1, 0, 0, 1, 5e5, 5e5]);
                    glyph.run(operators);
                    const { x0, y0, x1, y1, contains, clips, isThin } = glyph.covers[0] || {};
                    if (glyph.covers.length === 1 && !contains && !isThin && clips.length === 0 && glyph.chars.length + glyph.images.length === 0) {
                        boxes.set(id, [x0 - 5e5, y0 - 5e5, x1 - 5e5, y1 - 5e5]);
                    }
                }
            }
            return boxes.get(id);
        };
    }

    /** Tells whether a glyph of a font that draws its letters itself (Type 3) draws nothing at all */
    emptyGlyphs(font) {
        const drawn = font && font.isType3Font ? font.charProcOperatorList : null;
        const known = new Map();
        const isPainted = (operator, args) => {
            const name = this.names.get(operator) || '';
            if (name === 'constructPath') return args[0] !== this.library.OPS.endPath;
            return /^(?:show|nextLine.*Show|shading|paint(?!Form)|fill|stroke|eoFill|closeFill|closeEOFill|closeStroke|rawFill)/.test(name);
        };
        return ({ operatorListId: id }) => {
            if (!drawn || !id) return false;
            if (!known.has(id)) {
                const operators = typeof drawn.get === 'function' ? drawn.get(id) : drawn[id];
                // (One that couldn't be read has no operators at all, not even its width)
                known.set(id, Boolean(operators && operators.fnArray && operators.fnArray.length > 0) &&
                    !operators.fnArray.some((operator, i) => isPainted(operator, operators.argsArray[i] || [])));
            }
            return known.get(id);
        };
    }

    /** Whether some of a letter shows through the shapes it is clipped to: its points are given */
    isInClip(points) {
        const { clipShapes } = this.state;
        // An outline of very many points is no plain shape; the letter is kept
        if (clipShapes.reduce((count, { outlines }) => count + outlines.reduce((all, { length }) => all + length, 0), 0) > 3000) return true;
        return points.some(([x, y]) => clipShapes.every(({ outlines, evenOdd }) =>
            isInside(outlines, evenOdd, x, y) || isOnOutline(outlines.map(outline => ({ outline, closed: true })), 1, x, y)));
    }

    showText(glyphs) {
        const state = this.state;
        const { font, fontSize } = state;
        const key = `${this.scope}#${++this.texts}`;
        if (!font || fontSize === 0) return;
        const show = this.shows++;
        const text = multiplyMatrix(state.ctm, state.textMatrix);
        const advance = fontSize * font.matrix[0];
        const hScale = state.hScale * state.direction;
        // How far up a share of the letters' height is: a negative size turns them upside down too
        const rise = fontSize * font.height * state.direction;
        // The way the line runs, in degrees clockwise on the page
        const exactAngle = Math.atan2(text[1] * hScale, text[0] * hScale) * 180 / Math.PI + (font.vertical ? 90 : 0);
        const angle = Math.round(exactAngle);
        // Text a little askew on a level page stays on one line: its own height at its start
        const slope = Math.abs(exactAngle) <= 2 ? Math.tan(exactAngle * Math.PI / 180) : 0;
        const size = fontSize * font.height * Math.hypot(text[2], text[3]);
        // Letters slanted by the matrix rather than by the font
        const slant = Math.abs(text[0] * text[2] + text[1] * text[3]) /
            ((Math.hypot(text[0], text[1]) * Math.hypot(text[2], text[3])) || 1);
        // Outlined only, or outlined around white or around next to nothing: the outline is what is seen
        const isOutline = state.mode === 1 || state.mode === 5;
        const isBoth = state.mode === 2 || state.mode === 6;
        const isWhite = color => color !== null && brightness(color) > 250;
        const [filled, stroked] = [this.ink(), this.ink(true)];
        const isHollow = isBoth && filled.shown < 0.5 && stroked.shown > filled.shown;
        const usesStroke = isOutline || isHollow || (isBoth && isWhite(state.fill));
        const { color: ink, isWhole, shading } = usesStroke ? stroked : filled;
        const solid = isWhole ? ink : null;
        const alpha = this.opacity(usesStroke);
        const isMask = this.hiddenDepth > 0;
        const hidden = !(this.visible || (isMask && this.contentStack.every(Boolean))) || (this.opacity(isOutline) === 0 && !(isBoth && stroked.shown > 0));
        const invisible = state.mode === 3 || state.mode === 7;
        // Painted with a pattern that draws nothing, or little
        const isUnpainted = !isMask && (usesStroke ? stroked : filled).shown === 0 && alpha > 0;
        const isSparse = !isMask && !isWhole && (usesStroke ? stroked : filled).share < 0.2;
        // Filled and outlined: how word processors draw bold in a font without one
        const outlined = state.mode === 2 && state.lineWidth > 0 && !isHollow;
        if (font.failed && glyphs.length === 0 && !hidden && !invisible && !isMask) this.missing++;

        const scale = Math.hypot(text[0], text[1]) * Math.abs(hScale);
        const startX = mapPoint(text, state.x, state.y + state.rise)[0];
        const clipped = [];
        const blocks = [];
        let isAlone = true; // Whether nothing but blocks is drawn in this piece
        const masks = state.masked && state.softMask ? [...state.group.masks, state.softMask] : state.group.masks;
        // A letter cut off at the side of an area narrower than the page is noted, if the rest of its line is written
        const isCut = state.clip.x0 > 0 || state.clip.x1 < this.pageBox.x1 || state.clipShapes.length > 0;
        const clipSides = `${state.clip.x0.toFixed(1)} ${state.clip.x1.toFixed(1)}`;
        const cutOff = (string, middle, letter) => {
            // (null: one only the text given for it names, see givenTexts)
            if (string !== ' ' && !isMask && !invisible && isInBox(this.pageBox, ...middle)) this.cut.push({ text: string, ...letter });
        };
        let x = 0;
        for (const glyph of glyphs) {
            if (typeof glyph === 'number') {
                x += (font.vertical ? 1 : -1) * glyph * fontSize / 1000;
                continue;
            }
            const spacing = (glyph.isSpace ? state.wordSpacing : 0) + state.charSpacing;
            const width = font.vertical ? 0 : glyph.width * advance;
            // Without a width in the file it moves nothing on, and yet it takes up room on the page
            const isGuessed = glyph.width === 0 && !font.vertical && !font.embedded && !font.isType3 && !font.failed && /^(?![\p{M}\p{Lm}\p{Sk}\p{C}\p{Z}])./u.test(glyph.unicode || '');
            const seen = isGuessed ? usualWidth(glyph.unicode, font.family === 'Courier New') * fontSize : width;
            // Vertical text goes down from its position, each letter's middle under it
            const [x0, y0] = font.vertical ? mapPoint(text, state.x, state.y + state.rise - x) : mapPoint(text, state.x + x * hScale, state.y + state.rise);
            const [x1, y1] = font.vertical ? [x0, y0] : mapPoint(text, state.x + (x + seen) * hScale, state.y + state.rise);
            const middle = [(x0 + x1) / 2, (y0 + y1) / 2 - size / 3];
            // Up the middle of the letter: from just above its baseline to the height of small letters
            const [across, down, heights] = font.vertical ? [0, x, [-0.7, -0.5, -0.3]] : [(x + seen / 2) * hScale, 0, [0.08, 0.25, 0.42]];
            const body = heights.map(share => mapPoint(text, state.x + across, state.y + state.rise - down + rise * share));
            if (font.vertical) x += (glyph.vmetric ? -glyph.vmetric[0] : 1 / font.matrix[0]) * advance - spacing * state.direction;
            else x += width + spacing * state.direction;

            if (hidden) continue;
            const string = glyphText(glyph, font);
            if (string === '') continue;
            if (string !== ' ' && !BLOCKS[string] && !(font.isType3 && font.solidBox(glyph))) isAlone = false;
            if (this.given) this.given.drawn++;
            const place = isCut ? `${Math.round(y0)} ${clipSides}` : null;
            if (middle[0] < state.clip.x0 - 1 || middle[0] > state.clip.x1 + 1) {
                if (isCut && y0 > state.clip.y0 && y0 - size / 3 < state.clip.y1) cutOff(string, middle, { x0: Math.min(x0, x1), x1: Math.max(x0, x1), y: y0, size, spaced: Math.max(0, spacing * scale), place });
                continue;
            }
            // Of an upright letter, a third of its small letters' height has to show. The size of a font
            // known only by the box around its letters, and how high a turned letter reaches, are less certain
            const isSized = Math.abs(angle) <= 2 && !font.isBoxed;
            const [from, to] = isSized ? [y0 - size / 2, y0] : [middle[1] - size, middle[1] + size];
            if (Math.min(to, state.clip.y1) - Math.max(from, state.clip.y0) < (isSized ? size / 6 : 0)) continue;
            if (state.clipShapes.length > 0 && !this.isInClip([-0.15, 0.05, 0.25, 0.45, 0.7].flatMap(up => [0.05, 0.3, 0.5, 0.7, 0.95].map(along => (font.vertical
                ? mapPoint(text, state.x + (along - 0.5) * fontSize, state.y + state.rise - down + rise * (up - 0.8))
                : mapPoint(text, state.x + across + seen * hScale * (along - 0.5), state.y + state.rise + rise * up)))))) {
                cutOff(string, middle, { x0: Math.min(x0, x1), x1: Math.max(x0, x1), y: y0, size, spaced: Math.max(0, spacing * scale), place });
                continue;
            }
            const code = glyph.originalCharCode;
            if (!font.codes.has(code)) {
                font.codes.set(code, {
                    text: glyph.unicode || '', raw: glyph.unicode === String.fromCharCode(code), // As pdf.js makes it
                    width: isGuessed ? seen / fontSize : glyph.width * font.matrix[0], unread: string === null
                });
            }
            const char = {
                text: string === null ? '\uFFFD' : string, unread: string === null, code, soft: string === '-' && /\u00AD$/.test(glyph.unicode),
                x0: Math.min(x0, x1), x1: Math.max(x0, x1), y: y0 - (x0 - startX) * slope, size, angle, exactAngle, show, font,
                breadth: size * scale / (Math.hypot(text[2], text[3]) || 1), // Its size sideways
                // Its place among the page's letters, and in the painting order everything on the page has
                order: this.drawn++, painted: this.order, given: this.given, body, isTied: string === ' ' && /[\u00A0\u202F]/.test(glyph.unicode),
                // Of a turned letter, where its baseline starts and ends
                ...(Math.abs(angle) > 2 ? { path: [x0, y0, x1, y1] } : {}),
                // Letter spacing is part of the letter, so spaced-out letters stay one word
                spaced: Math.max(0, spacing * scale), tracking: spacing * scale,
                // As it looks on white; `solid` is the ink itself, for what stands on another ground
                color: blendColor(solid, Math.max(alpha, MIN_TEXT_OPACITY)), solid, modes: [state.blend, state.group.blend].filter(mode => mode !== 'source-over'),
                // Only a hint of its color, to tell whether it shows: a pattern with gaps, a gradient
                ...(solid === null && (ink || shading) ? { hint: { color: ink, shading } } : {}),
                ...(isGuessed ? { isGuessed } : {}), isOutline: usesStroke, alpha, faint: alpha < 0.5, bold: font.bold || outlined, italic: font.italic || (slant > 0.15 && slant < 0.6)
            };
            if (isMask) {
                this.maskStack[this.maskStack.length - 1].push(char);
            } else if (invisible || (font.isType3 && string !== null && string !== ' ' && font.isEmpty(glyph))) {
                if (string !== ' ') {
                    this.invisible++;
                    char.invisible = true;
                }
                if (state.mode === 7) clipped.push(char);
            } else {
                const shown = masks.map(mask => shownThroughMask(mask, { x0: char.x0, x1: char.x1, y0: middle[1] - size / 6, y1: middle[1] + size / 6 }));
                if (shown.includes(0) || isUnpainted) {
                    if (string !== ' ') this.masked.push(char);
                    continue;
                }
                if ((shown.includes(null) || isSparse) && string !== ' ') this.faded++;
                if (isCut) char.place = place;
                this.chars.push(char);
                if (string !== ' ' && this.scope) this.drawnIn.add(this.scope);
                // A character that is a solid block hides what it is typed over
                const share = BLOCKS[string];
                const solidBox = font.isType3 ? font.solidBox(glyph) : null;
                if ((share || solidBox) && !isOutline && !font.vertical) {
                    char.isBlock = true;
                    char.isBar = Boolean(solidBox) && !share && isBlockShaped(solidBox, font.matrix);
                    const at = (along, up) => mapPoint(text, state.x + (x - width - spacing * state.direction + along) * hScale, state.y + state.rise + up * state.direction);
                    const [left, bottom, right, top] = solidBox ? solidBox.map((value, i) => value * font.matrix[i % 2 ? 3 : 0] * fontSize)
                        : share.map((value, i) => value * (i % 2 ? fontSize : seen));
                    const points = [at(left, bottom), at(right, bottom), at(right, top), at(left, top)];
                    blocks.push({ char, key, box: boxAround(points), points, color: blendColor(state.fill || '#000000', this.opacity()) });
                    if (Math.abs(angle) <= 2) this.addCover({ ...boxAround([at(left, bottom), at(right, top)]), glyph: char, paint: state.fill }, blendColor(state.fill, this.opacity()), this.hiding(state.fill));
                }
            }
        }
        for (const block of blocks) this.blocks.push({ ...block, isAlone });
        // A new list: the ones saved with `q` are clipped to only their own letters
        if (clipped.length > 0) state.clipLetters = [...state.clipLetters, ...clipped];
        if (font.vertical) state.y -= x;
        else state.x += x * hScale;
    }

    /**
     * Show the letters a painted area is seen through: a heading filled with a gradient is drawn by
     * clipping to its letters, or by masking with them, and painting over that
     * @param {Object} box - The area painted
     * @param {?string} color - Its color, or null for a gradient, a pattern or a picture
     * @returns {boolean} Whether only letters show of it
     */
    showThrough(box, color) {
        const letters = [...(this.state.mask || []), ...this.state.clipLetters];
        const area = intersectBoxes(box, this.state.clip);
        for (const letter of letters) {
            const middle = [(letter.x0 + letter.x1) / 2, letter.y - letter.size / 3];
            if (letter.shown || middle[0] < area.x0 || middle[0] > area.x1 || middle[1] < area.y0 || middle[1] > area.y1) continue;
            letter.shown = true;
            if (letter.invisible) this.invisible--;
            this.chars.push({ ...letter, invisible: false, order: this.drawn++, painted: this.order, color, solid: color });
        }
        return letters.length > 0;
    }

    /** Read the text of a pattern an area is filled with; one that repeats is only noted, see `repeated` */
    showPattern(box) {
        const [, color, operators, matrix, bbox, xStep, yStep] = this.state.pattern;
        let repeats = false;
        const { stack, state, order, paths, texts } = this;
        const counts = [this.blocks, this.rules, this.fills, this.whites, this.backdrops, this.images, this.drawings, this.covers, this.unclear, this.veils, this.shapes, this.absent].map(list => [list, list.length]);
        const letters = this.chars.length;
        const group = { ...state.group, alpha: this.opacity() };
        const { clip } = state;
        this.stack = [];
        this.resetState();
        if (matrix) this.transform(...matrix);
        // The repetition at the area's middle
        const [a, b, c, d, e, f] = this.state.ctm;
        const determinant = a * d - b * c;
        if (bbox && xStep && yStep && determinant) {
            const [x, y] = [(box.x0 + box.x1) / 2 - e, (box.y0 + box.y1) / 2 - f];
            this.transform(1, 0, 0, 1, Math.floor(((d * x - c * y) / determinant - bbox[0]) / xStep) * xStep,
                Math.floor(((a * y - b * x) / determinant - bbox[1]) / yStep) * yStep);
            const step = mapBox([a, b, c, d, 0, 0], 0, 0, Math.abs(xStep), Math.abs(yStep));
            repeats = boxWidth(box) > boxWidth(step) * 1.5 || boxHeight(box) > boxHeight(step) * 1.5;
        }
        this.state.clip = intersectBoxes(clip, box);
        this.state.group = group;
        if (color) this.state.fill = this.state.stroke = pdfColor(color);
        this.run(operators);
        Object.assign(this, { stack, state, order, paths, texts });
        // All of it is painted when the area is
        for (let i = letters; i < this.chars.length; i++) this.chars[i].painted = order;
        for (const [list, count] of counts) list.length = count;
        if (this.chars.length === letters) this.missing++;
        // Text all over an area is its background, such as a watermark: in the lines over it, it
        // would stand between their letters
        if (repeats) {
            this.repeated.push(this.chars.splice(letters));
        }
    }

    clip() { this.pendingClip = 'nonzero'; }
    eoClip() { this.pendingClip = 'evenodd'; }

    constructPath(paint, data, bounds) {
        const state = this.state;
        const operation = this.names.get(paint);
        this.paths++;
        const paints = this.visible && bounds && data && data[0] && operation !== 'endPath';
        if (paints) this.paintPath(operation, data[0]);
        else if (this.maskPaints.length > 0 && bounds && data && data[0] && /fill|stroke/i.test(operation)) {
            const isFill = /fill/i.test(operation);
            const outlines = isFill ? readSubpaths(data[0], state.ctm).map(({ outline }) => outline) : [];
            this.paintMask(growBox(mapBox(state.ctm, ...bounds), isFill ? 0 : state.lineWidth), isFill ? state.fill : state.stroke, outlines.length === 1 && isUprightRectangle(outlines[0]));
        }
        if (this.pendingClip) {
            if (bounds) {
                const box = mapBox(state.ctm, bounds[0], bounds[1], bounds[2], bounds[3]);
                state.clip = intersectBoxes(state.clip, box);
                // A clip that doesn't fill its box hides nothing in the corners it leaves out
                const outlines = data && data[0] ? readSubpaths(data[0], state.ctm).map(({ outline }) => outline) : [];
                if (outlines.some(outline => !isUprightRectangle(outline)) || outlines.length > 1) {
                    state.clipShapes = [...state.clipShapes, { outlines, evenOdd: this.pendingClip === 'evenodd' }];
                }
            }
            this.pendingClip = null;
        }
    }

    /**
     * Sort a painted path into lines, filled rectangles and drawings
     * @param {string} operation - The paint operator
     * @param {ArrayLike<number>} data - pdf.js's path: each operator's code, then its coordinates
     */
    paintPath(operation, data) {
        const { ctm, clip, mask } = this.state;
        const strokes = /stroke/i.test(operation) && this.opacity(true) > 0;
        const fills = /fill/i.test(operation) && this.opacity() > 0;
        if (!fills && !strokes) return;
        // Through a soft mask (a blurred shadow) an area's own color isn't what is seen
        const color = { stroke: mask ? null : blendColor(this.state.stroke, this.opacity(true)), fill: mask ? null : this.state.fill };
        const ruled = isStroke => {
            const own = isStroke ? color.stroke : color.fill;
            return own !== null || mask ? own : blendColor(this.lineColor(isStroke), this.opacity(isStroke));
        };
        const subpaths = readSubpaths(data, ctm).filter(({ points }) => points.length > 1);
        if (subpaths.length === 0) return;
        const evenOdd = /^(?:closeEO|eo)/i.test(operation);
        const width = this.state.lineWidth * Math.sqrt(Math.abs(ctm[0] * ctm[3] - ctm[1] * ctm[2]));
        const outlines = subpaths.map(({ outline }) => outline);
        const whole = subpaths.map(({ points }) => boxAround(points)).reduce(unionBoxes);
        if (fills && (mask || this.state.clipLetters.length > 0 || this.state.pattern)) {
            if (this.showThrough(whole, blendColor(this.state.fill, this.opacity()))) return;
            if (this.state.pattern) this.showPattern(intersectBoxes(whole, clip));
        }
        if (fills && this.opacity() < 1) color.fill = blendColor(color.fill, this.opacity(), this.colorUnder(whole));
        if (fills) {
            const hiding = this.hiding(this.state.fill);
            const tile = this.state.isTiled && this.state.fill === null && !mask ? this.tile() : null;
            const paint = mask ? null : tile && tile.isWhole ? tile.color : this.state.fill;
            const seen = tile ? paint : color.fill;
            const shading = this.state.fill === null && !mask ? this.state.shading : null;
            if (tile && !tile.isWhole && tile.share >= 0.5 && this.opacity() >= 0.5) {
                this.veils.push({ ...intersectBoxes(whole, clip), order: this.order, contains: (x, y) => isInside(outlines, evenOdd, x, y), clips: this.state.clipShapes });
            }
            // Each of several bars drawn at once hides what is under it as one alone does
            const bars = separateRectangles(outlines);
            for (const bar of bars) this.addCover({ ...bar, paint, shading }, seen, hiding);
            if (bars.length === 0) this.addCover({ ...whole, paint, shading, contains: (x, y) => isInside(outlines, evenOdd, x, y) }, seen, hiding);
        }
        if (strokes && this.state.stroke === null && this.state.strokeTile && !mask) {
            const { isWhole, color: own } = this.tile(true);
            if (isWhole && own) color.stroke = blendColor(own, this.opacity(true));
        }
        if (strokes && width >= 1) {
            const { lineCap } = this.state;
            this.addCover({ ...strokeBox(subpaths, width / 2, lineCap), paint: mask ? null : this.state.stroke, isThin: width <= MAX_RULE_THICKNESS, contains: (x, y) => isOnOutline(subpaths, width / 2, x, y, lineCap) },
                color.stroke, this.hiding(this.state.stroke, true));
        }
        this.addShapes(subpaths, { fills, strokes, evenOdd, width, color });

        const rectangles = [];
        for (const subpath of subpaths) {
            const { points, curved, closed } = subpath;
            const box = boxAround(points);
            const isThin = Math.min(boxWidth(box), boxHeight(box)) <= MAX_RULE_THICKNESS;
            const edges = points.map((point, i) => [point, points[i + 1] || (closed || fills ? points[0] : null)]).filter(edge => edge[1]);
            const isSquare = edges.every(([a, b]) => Math.abs(a[0] - b[0]) <= RULE_SLANT || Math.abs(a[1] - b[1]) <= RULE_SLANT);

            // A small "1" or "/" drawn as a shape is as thin as a line, but no plain bar, nor one with
            // its ends cut slanting, as where two borders of a cell meet
            const isSlanted = edges.some(([a, b]) => Math.abs(a[0] - b[0]) > RULE_SLANT && Math.abs(a[1] - b[1]) > boxHeight(box) / 2);
            const isLetter = Math.max(boxWidth(box), boxHeight(box)) < 12 && (curved || (boxHeight(box) >= 3.5 && (isSlanted || subpath.outline.length > 6)));
            if (fills && !strokes && isThin && !isLetter) {
                this.addRule(box, ruled(false), Math.min(boxWidth(box), boxHeight(box)), true);
            } else if (curved || !isSquare || (isThin && isLetter && !strokes)) {
                this.addDrawing(box, strokes ? width : 0, { ...subpath, fills, strokes, color: fills ? color.fill : color.stroke });
            } else {
                if (fills) rectangles.push(box);
                if (strokes) {
                    const style = this.dashStyle();
                    for (const edge of edges) {
                        if (width < MIN_BAND_THICKNESS) this.addRule(boxAround(edge), ruled(true), width, false, style);
                        else this.addFill(intersectBoxes(growAcross(boxAround(edge), width / 2), clip), color.stroke);
                    }
                }
            }
        }
        // One rectangle just inside another in the same path is a frame drawn as an area
        const nearby = nearbyBoxes(rectangles, MAX_RULE_THICKNESS);
        for (const box of rectangles) {
            const near = nearby(box);
            const inner = near.find(other => other !== box && other.x0 >= box.x0 && other.x1 <= box.x1 &&
                other.y0 >= box.y0 && other.y1 <= box.y1 && other.x0 - box.x0 <= MAX_RULE_THICKNESS &&
                box.x1 - other.x1 <= MAX_RULE_THICKNESS && other.y0 - box.y0 <= MAX_RULE_THICKNESS && box.y1 - other.y1 <= MAX_RULE_THICKNESS);
            const isInner = near.some(other => other !== box && boxArea(other) > boxArea(box) &&
                Math.abs(other.x0 - box.x0) <= MAX_RULE_THICKNESS && Math.abs(other.y1 - box.y1) <= MAX_RULE_THICKNESS &&
                Math.abs(other.x1 - box.x1) <= MAX_RULE_THICKNESS && Math.abs(other.y0 - box.y0) <= MAX_RULE_THICKNESS);
            if (inner && !isInner) {
                const thickness = Math.max(inner.x0 - box.x0, inner.y0 - box.y0, 0.25);
                this.addRule({ ...box, y1: inner.y0 }, color.fill, thickness);
                this.addRule({ ...box, y0: inner.y1 }, color.fill, thickness);
                this.addRule({ ...box, x1: inner.x0 }, color.fill, thickness);
                this.addRule({ ...box, x0: inner.x1 }, color.fill, thickness);
            } else if (!isInner) {
                this.addFill(intersectBoxes(box, clip), color.fill);
            }
        }
    }

    /** The color of the filled area an area lies on, or white */
    colorUnder(box) {
        const [x, y] = [(box.x0 + box.x1) / 2, (box.y0 + box.y1) / 2];
        for (let i = this.fills.length - 1; i >= 0; i--) {
            const fill = this.fills[i];
            if (x > fill.x0 && x < fill.x1 && y > fill.y0 && y < fill.y1) return fill.color;
        }
        return '#FFFFFF';
    }

    /** Keep small shapes as they are painted: the outline and the mark of a check box */
    addShapes(subpaths, { fills, strokes, evenOdd, width, color }) {
        const isSmall = box => Math.max(boxWidth(box), boxHeight(box)) <= MAX_CHECK_BOX * 1.5;
        const groups = isSmall(subpaths.map(({ points }) => boxAround(points)).reduce(unionBoxes)) ? [subpaths] : subpaths.map(subpath => [subpath]);
        for (const group of groups) {
            const box = group.map(({ points }) => boxAround(points)).reduce(unionBoxes);
            if (!isSmall(box)) continue;
            this.shapes.push({
                ...box, subpaths: group, evenOdd, width, order: this.order,
                fill: fills ? color.fill || '#808080' : null, stroke: strokes ? color.stroke || '#808080' : null
            });
        }
    }

    /** How the lines stroked now are broken up: 'dashed', 'dotted' or, for a whole line, null */
    dashStyle() {
        const { dash, lineWidth } = this.state;
        if (!dash) return null;
        return dash[0] <= lineWidth * 1.5 && dash.length <= 2 ? 'dotted' : 'dashed';
    }

    /**
     * @param {boolean} [isArea] - Drawn as a thin filled area, not as a line
     * @param {?string} [style] - See dashStyle
     */
    addRule(box, color, thickness, isArea = false, style = null) {
        const horizontal = boxWidth(box) >= boxHeight(box);
        const shown = intersectBoxes(box, {
            x0: this.state.clip.x0 - 1, y0: this.state.clip.y0 - 1, x1: this.state.clip.x1 + 1, y1: this.state.clip.y1 + 1
        });
        if (shown.x1 < shown.x0 || shown.y1 < shown.y0) return;
        // White lines, and patterns, aren't ruling
        if (color === null || brightness(color) > 250) return;
        const length = horizontal ? boxWidth(shown) : boxHeight(shown);
        const at = horizontal ? (shown.y0 + shown.y1) / 2 : (shown.x0 + shown.x1) / 2;
        // Some programs draw a border twice as wide and clip half of it away (a chart's bar can be a wide one)
        const { clip } = this.state;
        const visible = Math.min(at + thickness / 2, horizontal ? clip.y1 : clip.x1) - Math.max(at - thickness / 2, horizontal ? clip.y0 : clip.x0);
        if (!isArea && thickness < 5 && visible > 0.1 && visible < thickness * 0.7) thickness = visible;
        (length < 1 ? this.dots : this.rules).push({
            horizontal, at, from: horizontal ? shown.x0 : shown.y0, to: horizontal ? shown.x1 : shown.y1,
            thickness: Math.max(thickness, 0.25), color, isArea, order: this.order, path: this.pathKey(), ...(style ? { style } : {}),
            // Dashes no longer than the line is wide, or little more, are dots
            isDotted: Boolean(style) && this.state.dash[0] <= this.state.lineWidth * 2.5
        });
    }

    addFill(box, color) {
        if (boxWidth(box) < 1 || boxHeight(box) < 1) return;
        if (color === null) this.backdrops.push({ ...box, order: this.order, path: this.pathKey() });
        if (color !== null && brightness(color) > 250 && this.hides(color)) this.whites.push({ ...box, order: this.order });
        if (color === null || brightness(color) > 250) return;
        // What is under it shows through: a highlight, however late it is painted
        this.fills.push({ ...box, color, order: this.order, path: this.pathKey(), isClear: !this.hides(color) });
    }

    /** A gradient, over all of the clip */
    shadingFill(id) {
        if (this.maskPaints.length > 0) this.paintMask(this.state.clip, null, false);
        if (!this.visible || this.opacity() === 0 || this.showThrough(this.state.clip, null)) return;
        this.addFill(this.state.clip, null);
        this.addCover({ ...this.state.clip, shading: { id, matrix: this.state.ctm } }, null, this.hiding(null));
    }

    /** @param {Object} shape - What readSubpaths gives, with fills, strokes and color */
    addDrawing(box, width, shape) {
        const shown = intersectBoxes({ x0: box.x0 - width / 2, y0: box.y0 - width / 2, x1: box.x1 + width / 2, y1: box.y1 + width / 2 }, this.state.clip);
        if (shown.x1 <= shown.x0 || shown.y1 <= shown.y0) return;
        // White on white paper shows nothing
        const isWhite = shape.color !== null && brightness(shape.color) > 250;
        if (isWhite && ![this.fills, this.images, this.backdrops, this.drawings].some(items => items.some(item => boxesTouch(item, shown)))) return;
        const { points, outline, curved, closed, fills, strokes, color } = shape;
        this.drawings.push({ ...shown, points, outline, curved, closed, fills, strokes, color, width, order: this.order, path: this.pathKey() });
    }

    /**
     * A picture fills the unit square of the current matrix
     * @param {?string} id - pdf.js's name for its pixels
     * @param {?Object} pixels - Them, for a picture that comes with them
     */
    addImage(width, height, id = null, pixels = null, isMask = false) {
        if (this.maskPaints.length > 0) this.paintMask(mapBox(this.state.ctm, 0, 0, 1, 1), null, false);
        if (!this.visible || this.opacity() === 0) return;
        const ctm = this.state.ctm;
        const full = mapBox(ctm, 0, 0, 1, 1);
        if (this.showThrough(full, null)) return;
        const shown = intersectBoxes(full, this.state.clip);
        if (shown.x1 - shown.x0 < 0.5 || shown.y1 - shown.y0 < 0.5) return;
        const sides = [Math.hypot(ctm[0], ctm[1]), Math.hypot(ctm[2], ctm[3])];
        const image = {
            ...shown, dpi: Math.max(width / (sides[0] || 1), height / (sides[1] || 1)) * 72, order: this.order,
            id, pixels, isMask, matrix: ctm, alpha: this.opacity()
        };
        this.images.push(image);
        if (isMask) image.tone = this.state.fill === null ? 128 : brightness(this.state.fill);
        this.addCover({ ...shown, image }, null, this.hiding(isMask ? this.state.fill : null));
    }
    paintImageXObject(id, width, height) { this.addImage(width || 1, height || 1, id); }
    paintInlineImageXObject(image) { this.addImage((image && image.width) || 1, (image && image.height) || 1, null, image); }
    paintImageMaskXObject(image) {
        const { width = 1, height = 1, data = null } = image || {};
        // Its pixels, or pdf.js's name for them
        const isName = typeof data === 'string';
        this.addImage(width || 1, height || 1, isName ? data : null, isName ? null : image, true);
    }
    paintSolidColorImageMask() {
        // One pixel stretched over an area: a filled rectangle, or a line
        if (this.maskPaints.length > 0) this.paintMask(mapBox(this.state.ctm, 0, 0, 1, 1), this.state.fill, true);
        if (!this.visible) return;
        const color = blendColor(this.state.fill, this.opacity());
        const box = mapBox(this.state.ctm, 0, 0, 1, 1);
        if (this.showThrough(box, color) || color === null) return;
        const thickness = Math.min(boxWidth(box), boxHeight(box));
        if (thickness <= MAX_RULE_THICKNESS) this.addRule(box, color, thickness);
        else {
            this.addCover({ ...box, paint: this.state.fill }, color, this.hiding(this.state.fill));
            this.addFill(intersectBoxes(box, this.state.clip), color);
        }
    }
}

// The operators PdfPageInterpreter follows, by pdf.js's name: only these reach its methods
const PDF_OPERATORS = new Set(['save', 'restore', 'transform', 'paintFormXObjectBegin', 'paintFormXObjectEnd',
    'beginGroup', 'endGroup', 'beginMarkedContent', 'beginMarkedContentProps', 'endMarkedContent', 'beginAnnotation',
    'endAnnotation', 'setLineWidth', 'setLineCap', 'setDash', 'setFillRGBColor', 'setStrokeRGBColor', 'setFillColorN', 'setStrokeColorN', 'setGState',
    'beginText', 'setCharSpacing', 'setWordSpacing', 'setHScale', 'setLeading', 'setTextRise', 'setTextRenderingMode',
    'setFont', 'moveText', 'setLeadingMoveText', 'setTextMatrix', 'nextLine', 'showText', 'clip', 'eoClip', 'constructPath', 'shadingFill',
    'paintImageXObject', 'paintInlineImageXObject', 'paintImageMaskXObject', 'paintSolidColorImageMask']);

/**
 * The small angle nearly all of a page's letters share (a page scanned or printed askew), in degrees
 * clockwise; 0 when it is level, or only some of its text is slanted
 */
function commonSkew(chars) {
    if (chars.length === 0) return 0;
    const angles = chars.map(char => char.exactAngle).sort((a, b) => a - b);
    const middle = angles[Math.floor(angles.length / 2)];
    const share = angles.filter(angle => Math.abs(angle - middle) <= 0.5).length / angles.length;
    return Math.abs(middle) >= 0.1 && Math.abs(middle) <= MAX_PAGE_SKEW && share > 0.7 ? middle : 0;
}

/**
 * The way a page's text mostly runs (a scan or a sheet printed sideways): 0, 90, 180 or 270 degrees
 * clockwise. A line along the page's edge, as signing programs print there, says nothing of it: on a
 * scan, or under the last words of a letter, it can be most of the letters.
 */
function mainTurn(chars, { width, height }) {
    const counts = new Map();
    let all = 0;
    for (const { angle, x0, x1, y, size } of chars) {
        // Slanted text (a number printed across a scan) doesn't say which way the page is read, but a
        // page scanned askew does
        const isSlanted = Math.abs(angle - Math.round(angle / 90) * 90) > MAX_PAGE_SKEW;
        const turn = isSlanted ? null : ((Math.round(angle / 90) * 90) % 360 + 360) % 360;
        // How far across the page its line runs
        const across = turn === 180 ? y / height : (x0 + x1) / 2 / width;
        const edge = size <= SMALL_NOTE_SIZE ? SMALL_EDGE_NOTE : EDGE_NOTE;
        if (turn && (across < edge || across > 1 - edge)) continue;
        counts.set(turn, (counts.get(turn) || 0) + 1);
        all++;
    }
    const [main, count] = [...counts].sort((a, b) => b[1] - a[1])[0] || [0, 0];
    return main !== null && count > all * 0.7 ? main : 0;
}

/** The matrix that turns a page back by an angle around its middle */
function levelingMatrix(skew, { width, height }) {
    const [cos, sin] = [Math.cos(skew * Math.PI / 180), Math.sin(skew * Math.PI / 180)];
    const [x, y] = [width / 2, height / 2];
    return [cos, -sin, sin, cos, x - x * cos - y * sin, y + x * sin - y * cos];
}

/** Whether a letter, or any where its text is null, is among some others at its place, a point up or down */
function writtenPlaces(chars) {
    const spot = (text, x, y) => `${text} ${x} ${y}`;
    const written = new Set(chars.flatMap(char => [char.text, null].map(text => spot(text, Math.round(char.x0), Math.round(char.y)))));
    return ({ text, x0, y }) => [-1, 0, 1].some(dx => [-1, 0, 1].some(dy => written.has(spot(text, Math.round(x0) + dx, Math.round(y) + dy))));
}

/**
 * How many lines lost letters to the edge of a cell or another area their text is clipped to: a
 * part of the line is written, and the letters cut off aren't written anywhere in their place
 */
function cutLines({ cut, chars }, isWritten) {
    const shown = new Set(chars.filter(char => char.place && char.text !== ' ').map(char => char.place));
    return new Set(cut.filter(letter => shown.has(letter.place) && !isWritten(letter)).map(({ place }) => place)).size;
}

/**
 * Read one page: what it draws, turned so its text reads upright, and its annotations
 * @param {Object} library - pdf.js
 * @param {Object} page - pdf.js's page
 * @param {Map<string, Object>} fonts - The document's fonts, by pdf.js's name for them
 * @param {?Object} layers - The document's optional content, or null
 * @param {Object} letters - What is known of the fonts' letters, see learnLetters; and readMarks: see givenTexts
 * @returns {Promise<Object>} chars, invisible, missing, rules, fills, images, drawings... (see PdfPageInterpreter);
 *   chars without the letters something later is painted over, which are in hidden (see
 *   takeHiddenLetters); lost: the places of the pictures that can't be read, and absent how many of
 *   them the file doesn't hold; turned: text that doesn't run left to right, as { text, chars } per
 *   line; slanted: how many of its letters stand askew, not along an edge of the page or in a pale
 *   watermark; repeated: text of a pattern; repaired: see markUnidentified; masked: how many letters a
 *   mask hides; faded: how many it may, or something else covers in part; cut: see cutLines; width, height, rotation; skew: how far the page was turned to level its text, in degrees clockwise;
 *   annotations: see readPdfAnnotations; its links as { address, boxes }, where they are on the page
 */
async function readPdfPage(library, page, fonts, layers, letters) {
    const operators = await page.getOperatorList({ annotationMode: library.AnnotationMode.ENABLE });
    const annotations = await readPdfAnnotations(page);
    const given = await givenTexts(library.OPS, operators, letters.readMarks);
    const interpret = (rotation, skew = 0) => {
        const viewport = page.getViewport({ scale: 1, rotation });
        const base = multiplyMatrix(levelingMatrix(skew, viewport), viewport.transform);
        const interpreter = new PdfPageInterpreter(library, page.commonObjs, viewport, fonts, layers, base, annotations.icons, annotations.pens);
        interpreter.run(operators, given);
        return { interpreter, viewport, rotation, skew, base };
    };

    let result = interpret(page.rotate);
    const turn = mainTurn(result.interpreter.chars, result.viewport);
    if (turn !== 0) result = interpret(((page.rotate - turn) % 360 + 360) % 360);

    const skew = commonSkew(result.interpreter.chars);
    if (skew !== 0) result = interpret(result.rotation, skew);

    const { interpreter, viewport, rotation, base } = result;
    trimGuessedWidths(interpreter.chars);
    interpreter.chars = writeGivenLetters(interpreter.chars);
    annotations.links = annotations.links.map(({ address, areas }) => ({
        address,
        boxes: areas.map(area => {
            const [xs, ys] = [0, 1].map(side => area.filter((_, i) => i % 2 === side));
            const [x0, x1, y0, y1] = [Math.min(...xs), Math.max(...xs), Math.min(...ys), Math.max(...ys)];
            return boxAround([[x0, y0], [x1, y0], [x0, y1], [x1, y1]].map(([x, y]) => mapPoint(base, x, y)));
        })
    }));
    // One can also be drawn on the page itself, its field left empty over it
    const isOnPage = ({ value, rect }) => {
        const area = growBox(boxAround([viewport.convertToViewportPoint(rect[0], rect[1]), viewport.convertToViewportPoint(rect[2], rect[3])]), 3);
        const written = interpreter.chars.filter(({ x0, x1, y, size }) => isInBox(area, (x0 + x1) / 2, y - size / 3)).map(({ text }) => text).join('');
        return written.replace(/\s/g, '').includes(value.replace(/\s/g, ''));
    };
    annotations.fields = annotations.fields.filter(field => !interpreter.drawnIn.has(field.id) && !isOnPage(field)).map(({ text }) => text);
    for (const font of new Set(interpreter.chars.map(char => char.font))) await learnLetters(font, letters);
    const repaired = markUnidentified(interpreter.chars);
    await readPixels(page, interpreter.images);
    await readShadings(page, [...interpreter.covers, ...new Set(interpreter.chars.map(({ hint }) => hint).filter(Boolean))]);
    const isLost = image => !image.isMask && (image.pixels === null || isUndecoded(image, viewport));
    const lost = [...interpreter.images.filter(isLost), ...interpreter.absent];
    interpreter.images = interpreter.images.filter(image => !lost.includes(image) && !isTransparent(image));
    interpreter.unclear.push(...lost);
    interpreter.covers = interpreter.covers.filter(({ image }) => !image || !lost.includes(image));
    const hinted = interpreter.chars.filter(char => char.hint && takeHint(char));
    markSqueezed(interpreter.chars);
    const hidden = takeHiddenLetters(interpreter);
    // Light letters keep their color, as white text has it; others are written in the editor's
    for (const char of hinted) if (brightness(char.solid) > 200) char.color = blendColor(char.solid, Math.max(char.alpha, MIN_TEXT_OPACITY)); else char.solid = null;
    hidden.push(...takeHiddenShapes(interpreter, hidden));
    const isWritten = writtenPlaces(interpreter.chars);
    const isVeiled = ({ painted, body }) => interpreter.veils.some(veil => veil.order > painted && coversPoint(veil, ...body[1]));
    // (One or two letters are those a cell's background runs over)
    const partly = interpreter.chars.filter(char => char.isPartlyHidden && char.text !== ' ').length;
    const faded = interpreter.faded + (partly > 2 ? partly : 0) + (interpreter.veils.length > 0 ? interpreter.chars.filter(char => char.text !== ' ' && isVeiled(char)).length : 0);
    // What a font calls a block it covers others with is no letter: the page shows a bar
    const typedOver = new Set(hidden.filter(({ cover }) => cover.glyph && cover.glyph.isBar).map(({ cover: { glyph } }) => `${glyph.font.id} ${glyph.code}`));
    for (const char of interpreter.chars) if (char.isBar && typedOver.has(`${char.font.id} ${char.code}`)) char.text = '█';
    const upright = interpreter.chars.filter(char => Math.abs(char.angle) <= 2);
    const turned = new Map();
    for (const char of interpreter.chars) {
        if (Math.abs(char.angle) <= 2) continue;
        const key = `${char.angle} ${Math.round(char.angle % 180 === 90 || char.angle % 180 === -90 ? char.x0 : char.show)}`;
        if (!turned.has(key)) turned.set(key, []);
        turned.get(key).push(char);
    }

    const isSlanted = ({ angle, faint, color }) => Math.abs(angle - Math.round(angle / 90) * 90) > 2 && !faint && !(color && brightness(color) > 150);

    return {
        chars: upright,
        slanted: interpreter.chars.filter(isSlanted).length,
        turned: [...turned.values()].map(chars => ({ chars, text: chars.map(char => char.text).join('').replace(/\s+/g, ' ').trim() })).filter(({ text }) => text !== ''),
        repeated: [...new Set(interpreter.repeated.map(chars => drawnWords(chars).map(word => word.map(char => char.text).join('')).join(' ')))].filter(Boolean),
        repaired,
        invisible: interpreter.invisible,
        masked: interpreter.masked.filter(char => !isWritten(char)).length,
        // What no note may tell: masked, cut off, or drawn invisibly
        unseen: [...interpreter.masked, ...interpreter.cut],
        faded,
        cut: cutLines(interpreter, isWritten),
        missing: interpreter.missing,
        rules: interpreter.rules,
        dots: interpreter.dots,
        fills: interpreter.fills,
        whites: interpreter.whites,
        backdrops: interpreter.backdrops,
        images: interpreter.images,
        drawings: interpreter.drawings,
        shapes: interpreter.shapes,
        hidden,
        blocks: interpreter.blocks,
        layers,
        lost,
        absent: interpreter.absent.length,
        width: viewport.width,
        height: viewport.height,
        rotation,
        skew,
        annotations
    };
}

/**
 * Mark the letters that are squeezed until none can be made out: scaled to a hair's breadth, or all of a piece of text, three
 * and more, on top of each other. (Two can be one struck through or over another, a script's marks belong over their letter,
 * and narrow ones of condensed text come close to it among others that don't. Letters that are narrow themselves are as near
 * to each other without lying on top, so the steps are measured by their size sideways.)
 * @param {Array<Object>} chars - In the order they are drawn in; isSqueezed is set on them
 */
function markSqueezed(chars) {
    let piece = [];
    const close = () => {
        const steps = piece.slice(1).map((char, i) => Math.hypot(char.x0 - piece[i].x0, char.y - piece[i].y) / Math.min(char.size, char.breadth));
        if (new Set(piece.map(char => char.text)).size > 2 && sum(steps) < steps.length * 0.08) for (const char of piece) char.isSqueezed = true;
        piece = [];
    };
    for (const char of chars) {
        if (!/^[\p{L}\p{N}]/u.test(char.text) || char.isGuessed) continue;
        if (char.breadth <= 1 && char.size > 2) char.isSqueezed = true;
        if (piece.length > 0 && char.show !== piece[0].show) close();
        piece.push(char);
    }
    close();
}

/**
 * Give a letter painted with a gradient or a pattern the color it has all over, if it is one
 * @returns {boolean} Whether it has
 */
function takeHint(char) {
    const { color, colorAt } = char.hint;
    const points = [...char.body, ...pointsAcross(char, letterWidth(char) * 0.4, 5)];
    const colors = color ? [color] : colorAt ? points.map(([x, y]) => colorAt(x, y)) : [null];
    if (!colors.every(own => own && isSameColor(own, colors[0]))) return false;
    char.solid = colors[Math.floor(colors.length / 2)];
    return true;
}

/** Give each area painted with a gradient its colors: colorAt, see gradientColors, and all of them */
async function readShadings(page, covers) {
    await Promise.all(covers.filter(({ shading }) => shading && shading.id).map(async cover => {
        const objects = String(cover.shading.id).startsWith('g_') ? page.commonObjs : page.objs;
        const shading = await new Promise(resolve => { objects.get(cover.shading.id, resolve, () => resolve(null)); });
        cover.colorAt = gradientColors(shading, cover.shading.matrix);
        // (Without those pdf.js puts at the ends of one that stops there)
        const isOwn = (stop, i, stops) => !(i === 0 && stops[1][0] < 1e-4) && !(i === stops.length - 1 && stops[i - 1][0] > 1 - 1e-4);
        if (cover.colorAt) cover.colors = shading[3].filter(isOwn).map(([, color]) => pdfColor(color));
    }));
}

/**
 * Give each picture its pixels as pdf.js decoded them, or null for one it couldn't. They can still be
 * on their way when the page's operators are read.
 */
async function readPixels(page, images) {
    await Promise.all(images.filter(({ id }) => id !== null).map(async image => {
        const objects = image.id.startsWith('g_') ? page.commonObjs : page.objs;
        const pixels = await new Promise(resolve => { objects.get(image.id, resolve, () => resolve(null)); });
        image.pixels = pixels;
    }));
    for (const image of images) {
        if (image.pixels && image.pixels.bitmap && !image.pixels.data) image.pixels = copyBitmap(image.pixels.bitmap);
        // A stencil: painted in one color where its bits are 0
        if (image.isMask && image.pixels) image.pixels = { ...image.pixels, tone: image.tone, isStencil: image.pixels.kind !== 3 };
    }
}

/**
 * The pixels of a picture the browser decoded itself, in the form of those pdf.js decodes. Smaller, if
 * it is large: they only have to tell what the picture is, not to show it.
 */
function copyBitmap(bitmap) {
    const [width, height] = [bitmap.displayWidth || bitmap.width, bitmap.displayHeight || bitmap.height];
    const scale = Math.min(1, 1200 / Math.max(width, height));
    const canvas = document.createElement('canvas');
    [canvas.width, canvas.height] = [width, height].map(length => Math.max(1, Math.round(length * scale)));
    const context = canvas.getContext('2d', { willReadFrequently: true });
    context.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
    const copy = { width: canvas.width, height: canvas.height, kind: 3, data: context.getImageData(0, 0, canvas.width, canvas.height).data };
    canvas.width = canvas.height = 0;
    return copy;
}

/**
 * What a page's annotations hold that the UDF can't: links' addresses and places, remarks, attached files and
 * the values of form fields
 * @param {Object} page - pdf.js's page
 * @returns {Promise<{links: Array<{address: string, areas: Array<Array<number>>}>, remarks: Array<string>, files: Array<string>, fields: Array<{id: string, value: string, rect: Array<number>, text: string}>,
 *   unprinted: boolean, icons: Set<string>, pens: Map<string, number>}>}
 *   areas: the rectangles a link is over, as the PDF has them (readPdfPage turns them into boxes);
 *   files: their names, or what the PDF says of one without; unprinted: whether an annotation shows on
 *   screen but never prints; icons: the annotations that only show an icon on the page, by pdf.js's ids;
 *   pens: how wide the lines of those pdf.js draws itself are, where it takes them for 1 point
 */
async function readPdfAnnotations(page) {
    const result = { links: [], remarks: [], files: [], fields: [], unprinted: false, icons: new Set(), pens: new Map() };
    let annotations = [];
    try {
        annotations = await page.getAnnotations();
    } catch (error) {
        // Damaged annotations: the page itself still reads
    }
    for (const annotation of annotations) {
        const { subtype } = annotation;
        const flags = annotation.annotationFlags || 0;
        // Marks on the text and boxes over it are read as the screen shows them: without them, a
        // picture would show what they hide
        if (!(flags & ANNOTATION_HIDDEN_FLAGS) && !(flags & ANNOTATION_PRINT_FLAG) && !['Link', 'FileAttachment', ...ICON_ANNOTATIONS].includes(subtype)) result.unprinted = true;
        const text = ((annotation.contentsObj && annotation.contentsObj.str) || '').replace(/\s+/g, ' ').trim();
        // No viewer shows a hidden remark or a hidden file's icon: that there is one is told, but not what it says
        const quoted = said => (flags & ANNOTATION_HIDDEN_FLAGS ? '' : said);
        // A line as wide as its rectangle is high passes for a mistake there. Other programs draw it as
        // it says, and it can be the bar over a name.
        const { width, rawWidth } = annotation.borderStyle || {};
        if (DRAWN_ANNOTATIONS.includes(subtype) && !annotation.hasAppearance && width > 0 && rawWidth > width) result.pens.set(String(annotation.id), rawWidth);
        if (subtype === 'Link') {
            const address = annotation.unsafeUrl || annotation.url;
            // One over several lines can say which part of each it is on
            const quads = Array.from(annotation.quadPoints || []);
            const areas = Array.from({ length: Math.floor(quads.length / 8) }, (_, i) => quads.slice(i * 8, i * 8 + 8));
            if (address) result.links.push({ address: String(address), areas: areas.length > 0 ? areas : [annotation.rect || [0, 0, 0, 0]] });
            continue;
        }
        if (subtype === 'FileAttachment') {
            result.icons.add(String(annotation.id));
            // What it says when the PDF gives no name
            const name = annotation.file && annotation.file.filename !== 'unnamed' ? annotation.file.filename : '';
            result.files.push(quoted(name || text));
            continue;
        }
        if (REMARK_ANNOTATIONS.includes(subtype)) {
            if (ICON_ANNOTATIONS.includes(subtype)) result.icons.add(String(annotation.id));
            // Each remark's popup repeats it. Highlighting and lines are written; only what someone
            // wrote about them is left out.
            if (subtype !== 'Popup' && (text || !MARKUP_ANNOTATIONS.includes(subtype))) result.remarks.push(quoted(text));
            continue;
        }
        // A text box or stamp whose look the file doesn't hold: pdf.js draws nothing for it
        if ((subtype === 'FreeText' || subtype === 'Stamp') && !annotation.hasAppearance && !(flags & ANNOTATION_HIDDEN_FLAGS)) {
            result.remarks.push(text || (subtype === 'Stamp' ? 'Stamp' : ''));
            continue;
        }
        if (subtype === 'Widget' && ['Tx', 'Ch'].includes(annotation.fieldType) && !annotation.password && !(flags & ANNOTATION_HIDDEN_FLAGS)) {
            // A choice is stored by a value of its own, shown by its name
            const nameOf = value => ((annotation.options || []).find(({ exportValue }) => exportValue === value) || { displayValue: value }).displayValue;
            const value = [annotation.fieldValue].flat().filter(one => typeof one === 'string').map(nameOf).join(', ').replace(/\s+/g, ' ').trim();
            const label = String(annotation.alternativeText || annotation.fieldName || '').trim();
            const rect = annotation.rect || [0, 0, 0, 0];
            // One without a size is hidden like one marked so
            const hasSize = Math.abs(rect[2] - rect[0]) > 1 && Math.abs(rect[3] - rect[1]) > 1;
            if (value && hasSize) result.fields.push({ id: String(annotation.id), value, rect, text: label ? `${label}: ${value}` : value });
        }
    }
    return result;
}

/**
 * Draw part of a page as a picture, on white: a picture or drawing in it, or all of it
 * @param {Object} library - pdf.js
 * @param {Object} page - pdf.js's page
 * @param {Object} options
 * @param {{x0: number, y0: number, x1: number, y1: number}} options.box - The part, in points
 * @param {number} options.rotation - The rotation the page was read at
 * @param {number} [options.skew] - How far it was turned back then, see readPdfPage
 * @param {number} options.dpi - Resolution
 * @param {boolean} options.whole - Draw everything, not only pictures and drawings
 * @param {boolean} options.rulings - Draw every straight line and rectangle too
 * @param {Set<string>} options.written - The paths left out otherwise, which the document writes
 *   itself: its tables' borders and its underlines (see PdfPageInterpreter.pathKey)
 * @param {Array<Object>} [options.blocks] - Letters that are solid blocks and cover a part of the picture, see
 *   PdfPageInterpreter: the only text drawn when not everything is
 * @param {?Object} [options.layers] - The document's optional content as the page was read with it
 * @param {Set<string>} options.icons - The annotations left out, see readPdfAnnotations
 * @param {Map<string, number>} [options.pens] - See there too
 * @param {boolean} options.unprinted - Whether the page has annotations that show but don't print
 * @param {boolean} [options.isPage] - The box is the whole page, which is a picture even if it is blank
 * @returns {Promise<?string>} A PNG or JPEG, whichever suits it, in Base64; null if nothing shows there
 */
async function renderPdfRegion(library, page, { box, rotation, skew = 0, dpi, whole, rulings, written, blocks = [], layers = null, icons, pens = new Map(), unprinted, isPage = false }) {
    const scale = dpi / 72;
    const { OPS } = library;
    const viewport = page.getViewport({ scale, rotation, offsetX: -box.x0 * scale, offsetY: -box.y0 * scale });
    // The page was read turned back level: turn it back the same way, around where its middle is here
    const [cos, sin] = [Math.cos(skew * Math.PI / 180), Math.sin(skew * Math.PI / 180)];
    const { width, height } = page.getViewport({ scale, rotation });
    const [x, y] = [width / 2 - box.x0 * scale, height / 2 - box.y0 * scale];
    const transform = skew === 0 ? null : [cos, -sin, sin, cos, x - x * cos - y * sin, y + x * sin - y * cos];
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(boxWidth(box) * scale));
    canvas.height = Math.max(1, Math.round(boxHeight(box) * scale));
    const hasLayers = Boolean(layers && layers.getOrder());
    const isDrawn = operatorFilter(OPS, { whole, written: rulings ? new Set() : written, icons, pens, texts: new Set(blocks.filter(({ isAlone }) => isAlone).map(({ key }) => key)) });
    try {
        const task = page.render({
            canvas,
            viewport,
            transform,
            background: '#FFFFFF',
            // Only annotations that never print, and layers, which can print otherwise than they show, need
            // the page drawn as on the screen, which is how it was read
            intent: unprinted || hasLayers ? 'display' : 'print',
            annotationMode: library.AnnotationMode.ENABLE,
            ...(hasLayers ? { optionalContentConfigPromise: Promise.resolve(layers) } : {}),
            operationsFilter: isDrawn
        });
        // For the screen, pdf.js draws a part in each animation frame, and a tab in the background gets
        // none. This is how it draws for print, in one go; it has no option for it.
        if (task._internalRenderTask) task._internalRenderTask._useRequestAnimationFrame = false;
        await task.promise;

        // Blocks drawn in one piece with other text, which the document writes
        const context = canvas.getContext('2d');
        context.setTransform(scale, 0, 0, scale, -box.x0 * scale, -box.y0 * scale);
        for (const { points, color } of whole ? [] : blocks.filter(({ isAlone }) => !isAlone)) {
            context.fillStyle = context.strokeStyle = color;
            context.beginPath();
            for (const point of points) context.lineTo(...point);
            context.closePath();
            context.fill();
            // Without its edge, what is under it would show faintly between two of them
            context.lineWidth = 1 / scale;
            context.stroke();
        }

        if (!isPage && isBlank(context.getImageData(0, 0, canvas.width, canvas.height).data)) return null;

        const encode = type => new Promise(resolve => canvas.toBlob(resolve, type, PICTURE_JPEG_QUALITY));
        const [png, jpeg] = [await encode('image/png'), await encode('image/jpeg')];
        const best = jpeg && (!png || jpeg.size < png.size * PNG_PREFERENCE) ? jpeg : png;
        if (!best) throw new Error('The browser could not encode a picture of the page');
        return arrayBufferToBase64(await best.arrayBuffer());
    } finally {
        // Free the pixels now rather than when the canvas is collected
        canvas.width = canvas.height = 0;
    }
}

/**
 * Which of a page's operators to draw, for renderPdfRegion. pdf.js asks about each in turn, and
 * the paths are counted as PdfPageInterpreter does, so both name them alike.
 * @returns {function(number, {fnArray: Array<number>, argsArray: Array}): boolean}
 */
function operatorFilter(OPS, { whole, written, icons, pens = new Map(), texts = new Set() }) {
    let at = 0;
    let scope = '';
    let paths = 0;
    let shows = 0;
    return (i, { fnArray, argsArray }) => {
        for (; at <= i; at++) {
            if (fnArray[at] === OPS.beginAnnotation) [scope, paths, shows] = [String(argsArray[at][0]), 0, 0];
            else if (fnArray[at] === OPS.endAnnotation) scope = '';
            else if (fnArray[at] === OPS.constructPath) paths++;
            else if (fnArray[at] === OPS.showText) shows++;
        }
        const operator = fnArray[i];
        // pdf.js reads its arguments after this
        if (operator === OPS.setLineWidth && pens.has(scope)) argsArray[i] = [pens.get(scope)];
        const paints = operator === OPS.showText || operator === OPS.constructPath || operator === OPS.shadingFill ||
            operator === OPS.paintImageXObject || operator === OPS.paintInlineImageXObject || operator === OPS.paintImageMaskXObject;
        if (paints && icons.has(scope)) return false;
        if (whole) return true;
        if (operator === OPS.showText) return texts.has(`${scope}#${shows}`);
        return operator !== OPS.constructPath || !written.has(`${scope}#${paths}`);
    };
}

/** Whether a drawn picture is nothing but paper: its pixels, four values each, are all but white */
function isBlank(pixels) {
    for (let i = 0; i < pixels.length; i += 4) {
        if (pixels[i] < 250 || pixels[i + 1] < 250 || pixels[i + 2] < 250) return false;
    }
    return true;
}
