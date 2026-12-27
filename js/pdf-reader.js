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
// The least opacity text is written with: paler, it couldn't be read
const MIN_TEXT_OPACITY = 0.15;
// The shortest side of a picture or drawing worth keeping, in points
const MIN_PICTURE_SIDE = 4;
// How far a line may stray from horizontal or vertical, in points
const RULE_SLANT = 0.6;

// The most a page's text may slant and still be turned back level, in degrees
const MAX_PAGE_SKEW = 10;

// Resolution limits of the pictures written: dots per inch, and pixels on the longer side
const PICTURE_MAX_DPI = 300;
const PICTURE_MIN_DPI = 96;
const PICTURE_MAX_PIXELS = 1500;
// A whole page written as a picture (a scan, or text that can't be read): readable when printed,
// at a few hundred kilobytes a page
const PAGE_PICTURE_DPI = 150;
const PICTURE_JPEG_QUALITY = 0.85;
// A PNG is kept unless a JPEG is smaller than this share of it: line art stays sharp as PNG
const PNG_PREFERENCE = 0.8;

// Annotation types that are remarks on the document rather than part of it
const REMARK_ANNOTATIONS = ['Text', 'Popup', 'Highlight', 'Underline', 'Squiggly', 'StrikeOut', 'Caret', 'FileAttachment'];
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

/**
 * The pdf.js options a file is opened with: nothing is requested over the network, and pictures
 * are decoded in JavaScript, since the page's policy allows neither connections nor WebAssembly
 * @param {Uint8Array} data - The file; pdf.js takes the buffer over
 * @returns {Object}
 */
function pdfOpenOptions(data) {
    const options = {
        data,
        verbosity: 0,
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

/** The box around some [x, y] points */
function boxAround(points) {
    const xs = points.map(point => point[0]);
    const ys = points.map(point => point[1]);
    return { x0: Math.min(...xs), y0: Math.min(...ys), x1: Math.max(...xs), y1: Math.max(...ys) };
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

/** Whether two boxes touch or overlap, allowing a gap between them */
function boxesTouch(a, b, gap = 0) {
    return a.x0 <= b.x1 + gap && b.x0 <= a.x1 + gap && a.y0 <= b.y1 + gap && b.y0 <= a.y1 + gap;
}

/** The box of a horizontal or vertical line */
function ruleBox({ horizontal, at, from, to }) {
    return horizontal ? { x0: from, x1: to, y0: at, y1: at } : { x0: at, x1: at, y0: from, y1: to };
}

/** Merge boxes that touch, until none do: strips of one picture, strokes of one drawing */
function mergeTouchingBoxes(items, gap) {
    let boxes = [...items].sort((a, b) => a.y0 - b.y0);
    for (;;) {
        const merged = [];
        for (const box of boxes) {
            const at = merged.findIndex(other => boxesTouch(other, box, gap));
            if (at < 0) merged.push({ ...box });
            else merged[at] = { ...unionBoxes(merged[at], box), dpi: Math.max(merged[at].dpi || 0, box.dpi || 0) };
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
                style.family = name.trim() || null;
            }
        }
    } catch (error) {
        // A table that points past the end: whatever was read before it stands
    }
    return style;
}

/**
 * The font text is written in: its family as the UYAP editor would know it, and its style
 * @param {Object} font - pdf.js's font object
 * @returns {{name: string, family: string, known: boolean, usual: boolean, bold: boolean, italic: boolean, symbol: ?string}}
 *   known is false when the PDF doesn't say which font it is and the family is a guess; usual is
 *   true for a font of PDF_FONT_FAMILIES. symbol names the SYMBOL_FONTS table that reads the
 *   characters of a symbol font, 'dingbats' for ZAPF_DINGBATS and 'other' for one without a table.
 */
function describePdfFont(font) {
    const name = String((font && font.name) || '').replace(/^[A-Z]{6}\+/, '').replace(/#20/g, ' ');
    const result = { name, family: 'Times New Roman', known: true, usual: false, bold: false, italic: false, symbol: null };
    const styled = value => ({
        bold: /bold|black|heavy|demi(?!light)|,b/i.test(value) || /[-,](?:bd|bdit|b|bi)$/i.test(value),
        italic: /italic|oblique|kursiv/i.test(value) || /[-,](?:it|bdit|i|bi)$/i.test(value)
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
        const fallback = (font && font.fallbackName) || 'serif';
        result.family = fallback === 'monospace' ? 'Courier New' : (fallback === 'sans-serif' ? 'Arial' : 'Times New Roman');
        result.known = Boolean(result.symbol);
    } else if (own.family && isSame(own.family, base)) {
        // The font's own record has the spaces its PDF name lacks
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
 * The text a glyph stands for, or null when the PDF doesn't say: its font has no map to Unicode,
 * or maps it to a private code no symbol table knows
 * @param {Object} glyph - pdf.js's glyph
 * @param {{symbol: ?string, known: boolean, usual: boolean}} style - The font, see describePdfFont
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
            const symbol = tables.map(table => symbolCharacter(table, low)).find(Boolean);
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

/** A '#RRGGBB' color painted on white with an opacity below 1 */
function blendOnWhite(color, alpha) {
    if (color === null || alpha >= 1) return color;
    const channels = [1, 3, 5].map(i => Math.round(255 - (255 - parseInt(color.substring(i, i + 2), 16)) * Math.max(0, alpha)));
    return `#${channels.map(value => value.toString(16).padStart(2, '0')).join('')}`.toUpperCase();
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

/** Whether a glyph is as wide as fonts make their space, in ems */
const isSpaceWide = width => width > 0.15 && width < 0.4;

/**
 * Find the letters a PDF doesn't identify although pdf.js gives a character for them. A font can
 * number its glyphs as it likes and say in a map (ToUnicode) which letter each number stands for;
 * for one the map lacks, pdf.js gives the character whose Unicode number that happens to be, so
 * "ş" reads "ġ" and "DAVA" reads "'$9$". Those are marked unread. Spaces the map lacks, or maps
 * to a control character, are put right: they show nothing, and their width tells them.
 * @param {Array<Object>} chars - A page's letters (see PdfPageInterpreter)
 */
function markUnidentified(chars) {
    const byFont = new Map();
    for (const char of chars) {
        if (!byFont.has(char.font)) byFont.set(char.font, []);
        byFont.get(char.font).push(char);
    }
    const words = drawnWords(chars);
    for (const [font, own] of byFont) {
        const unidentified = unidentifiedCodes(font, words);
        for (const char of own) {
            if (!unidentified.has(char.code)) continue;
            char.text = '\uFFFD';
            char.unread = true;
        }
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
}

/**
 * The codes of a font whose character is only the code's own number, not what the PDF says
 * @param {Object} font - See PdfPageInterpreter.fontNamed; font.codes holds every code seen so far
 * @param {Array<Array<Object>>} words - The page's words (see drawnWords)
 * @returns {Set<number>}
 */
function unidentifiedCodes(font, words) {
    const entries = [...font.codes].map(([code, entry]) => ({ code, ...entry }));
    const raw = entries.filter(entry => entry.raw);
    const none = new Set();
    if (raw.length === 0) return none;
    // Codes that would be common characters if they were Unicode, but stand for others
    const renumbered = entries.filter(entry => !entry.raw && entry.code < 0x250 && !/^[\s\0-\x1F\xAD-]*$/.test(entry.text)).length;
    if (renumbered <= (font.composite ? raw.length / 2 : raw.length)) {
        if (font.composite ? renumbered > 0 && raw.length < 3 || isUnicodeCoded(font, raw, words) : !isGarbled(font, raw, words)) return none;
        return new Set(raw.map(entry => entry.code));
    }

    const mapped = new Set(entries.filter(entry => !entry.raw).map(entry => entry.text));
    const digitWidth = (entries.find(entry => !entry.raw && /^\d$/.test(entry.text)) || {}).width;
    const seen = new Map(raw.map(entry => [entry.code, { good: 0, bad: 0 }]));
    for (const word of words) {
        word.forEach((char, i) => {
            if (char.font !== font || !seen.has(char.code)) return;
            seen.get(char.code)[isMisplaced(char.text, word[i - 1], word[i + 1]) ? 'bad' : 'good']++;
        });
    }
    // Now and then a letter's number is its own code: such a letter fits its words
    return new Set(raw.filter(({ code, text, width }) => code >= 0x80 || code <= 0x20 || mapped.has(text) || width === 0 ||
        (/\d/.test(text) && digitWidth !== undefined && Math.abs(digitWidth - width) > 0.005) ||
        (seen.get(code).bad > 0 && seen.get(code).bad >= seen.get(code).good)).map(entry => entry.code));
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
     */
    constructor(library, objects, viewport, fonts, layers, base = viewport.transform) {
        this.library = library;
        this.objects = objects;
        this.fonts = fonts;
        this.layers = layers;
        this.base = Array.from(base);
        this.pageBox = { x0: 0, y0: 0, x1: viewport.width, y1: viewport.height };
        this.names = new Map(Object.entries(library.OPS).map(([name, code]) => [code, name]));

        this.chars = [];    // Letters, in drawing order
        this.invisible = 0; // Letters drawn invisibly: the text layer of a scan read by OCR
        this.rules = [];    // Horizontal and vertical lines
        this.fills = [];    // Filled rectangles
        this.backdrops = []; // Areas filled with a gradient or a pattern
        this.images = [];   // Pictures' boxes
        this.drawings = []; // Curves' and slanted lines' boxes
        this.shows = 0;     // How many pieces of text were drawn, for `show`
        this.drawn = 0;     // How many letters were drawn, for `order`
        this.repeated = []; // Text repeated all over an area, once each
        this.missing = 0;   // Pieces of text that show on the page but can't be read or drawn at all

        this.stack = [];
        this.hiddenDepth = 0;
        this.groupStack = [];
        this.maskStack = [];  // The letters of the transparency masks being drawn
        this.maskLetters = []; // Those of the last one drawn, which SMask then puts to use
        this.contentStack = [];
        this.resetState();
    }

    resetState() {
        this.state = {
            ctm: this.base, clip: this.pageBox, fill: '#000000', stroke: '#000000', lineWidth: 1, alpha: 1, strokeAlpha: 1, groupAlpha: 1,
            // What a fill shows only through: a mask's letters (null without a mask), the letters clipped
            // to; and the operators of a pattern with text in it
            mask: null, clipLetters: [], pattern: null,
            font: null, fontSize: 0, direction: 1, charSpacing: 0, wordSpacing: 0, hScale: 1, leading: 0, rise: 0, mode: 0,
            textMatrix: [1, 0, 0, 1, 0, 0], x: 0, y: 0, lineX: 0, lineY: 0
        };
        this.pendingClip = false;
    }

    /** @param {{fnArray: Array<number>, argsArray: Array}} operators - See getOperatorList in pdf.js */
    run({ fnArray, argsArray }) {
        for (let i = 0; i < fnArray.length; i++) {
            const name = this.names.get(fnArray[i]);
            if (typeof this[name] === 'function' && PDF_OPERATORS.has(name)) this[name](...(argsArray[i] || []));
        }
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
        this.state.groupAlpha *= this.state.alpha;
        this.state.alpha = this.state.strokeAlpha = 1;
        const mask = Boolean(group && group.smask);
        this.groupStack.push(mask);
        if (mask) {
            this.hiddenDepth++;
            this.maskStack.push([]);
            this.state.groupAlpha = 1;
        }
    }
    endGroup() {
        if (this.groupStack.pop()) {
            this.hiddenDepth--;
            this.maskLetters = this.maskStack.pop();
        }
        this.restore();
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
        if (rect) this.state.clip = intersectBoxes(this.pageBox, mapBox(this.state.ctm, ...rect));
        if (transform) this.transform(...transform);
        if (matrix) this.transform(...matrix);
    }
    endAnnotation() {
        this.stack = [];
        this.resetState();
    }

    setLineWidth(width) { this.state.lineWidth = width; }
    setFillRGBColor(color) {
        this.state.fill = pdfColor(color);
        this.state.pattern = null;
    }
    setStrokeRGBColor(color) { this.state.stroke = pdfColor(color); }
    setFillColorN(...pattern) {
        this.state.fill = null;
        const operators = pattern[0] === 'TilingPattern' && pattern[2];
        this.state.pattern = operators && operators.fnArray && operators.fnArray.includes(this.library.OPS.showText) ? pattern : null;
    }
    setStrokeColorN() { this.state.stroke = null; }
    setGState(entries) {
        for (const [key, value] of entries) {
            if (key === 'LW') this.setLineWidth(value);
            else if (key === 'ca') this.state.alpha = value;
            else if (key === 'CA') this.state.strokeAlpha = value;
            else if (key === 'SMask') this.state.mask = value ? this.maskLetters : null;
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
            // A Type 3 font draws its letters itself, at a scale of its own. With a thousand units or
            // two to the em, as other fonts have, the size it is set in is the letters'; at another
            // scale (a bitmap font's) only the box around its letters tells.
            let height = 1;
            if (font && font.isType3Font && Math.abs(matrix[3]) > 1 / 200) {
                const box = font.bbox || [0, 0, 0, 0];
                height = Math.abs(box[3] - box[1]) * Math.abs(matrix[3]) || 1;
            }
            const description = describePdfFont(font);
            this.fonts.set(id, {
                id, ...description, matrix, height, vertical: Boolean(font && font.vertical), composite: Boolean(font && font.composite), isType3: Boolean(font && font.isType3Font),
                // pdf.js gives a message instead of a font it can't use, and no letters for its text
                embedded: Boolean(font && font.data),
                failed: !font || typeof font !== 'object',
                barcode: Boolean(font && ((font.data && BARCODE_FONT.test(description.name.toLowerCase().replace(/[\s_-]/g, ''))) ||
                    (font.isType3Font && drawsBars(this.library, font)))),
                codes: new Map() // Every code drawn: { text, raw, width, unread }, see markUnidentified
            });
        }
        return this.fonts.get(id);
    }

    showText(glyphs) {
        const state = this.state;
        const { font, fontSize } = state;
        if (!font || fontSize === 0) return;
        const show = this.shows++;
        const text = multiplyMatrix(state.ctm, state.textMatrix);
        const advance = fontSize * font.matrix[0];
        const hScale = state.hScale * state.direction;
        // The way the line runs, in degrees clockwise on the page
        const exactAngle = Math.atan2(text[1] * hScale, text[0] * hScale) * 180 / Math.PI + (font.vertical ? 90 : 0);
        const angle = Math.round(exactAngle);
        // Text a little askew on a level page stays on one line: its own height at its start
        const slope = Math.abs(exactAngle) <= 2 ? Math.tan(exactAngle * Math.PI / 180) : 0;
        const size = fontSize * font.height * Math.hypot(text[2], text[3]);
        // Letters slanted by the matrix rather than by the font
        const slant = Math.abs(text[0] * text[2] + text[1] * text[3]) /
            ((Math.hypot(text[0], text[1]) * Math.hypot(text[2], text[3])) || 1);
        // Outlined only, or outlined around white: the outline is what is seen
        const isOutline = state.mode === 1 || state.mode === 5;
        const isWhite = color => color !== null && brightness(color) > 250;
        const usesStroke = isOutline || ((state.mode === 2 || state.mode === 6) && isWhite(state.fill));
        const solid = usesStroke ? state.stroke : state.fill;
        const alpha = state.groupAlpha * (usesStroke ? state.strokeAlpha : state.alpha);
        const isMask = this.hiddenDepth > 0;
        const hidden = !(this.visible || (isMask && this.contentStack.every(Boolean))) || state.groupAlpha * (isOutline ? state.strokeAlpha : state.alpha) === 0;
        const invisible = state.mode === 3 || state.mode === 7;
        // Filled and outlined: how word processors draw bold in a font without one
        const outlined = state.mode === 2 && state.lineWidth > 0;
        if (font.failed && glyphs.length === 0 && !hidden && !invisible && !isMask) this.missing++;

        const scale = Math.hypot(text[0], text[1]) * Math.abs(hScale);
        const startX = mapPoint(text, state.x, state.y + state.rise)[0];
        const clipped = [];
        let x = 0;
        for (const glyph of glyphs) {
            if (typeof glyph === 'number') {
                x += (font.vertical ? 1 : -1) * glyph * fontSize / 1000;
                continue;
            }
            const spacing = (glyph.isSpace ? state.wordSpacing : 0) + state.charSpacing;
            const width = font.vertical ? 0 : glyph.width * advance;
            // Vertical text goes down from its position, each letter's middle under it
            const [x0, y0] = font.vertical ? mapPoint(text, state.x, state.y + state.rise - x) : mapPoint(text, state.x + x * hScale, state.y + state.rise);
            const [x1, y1] = font.vertical ? [x0, y0] : mapPoint(text, state.x + (x + width) * hScale, state.y + state.rise);
            const middle = [(x0 + x1) / 2, (y0 + y1) / 2 - size / 3];
            if (font.vertical) x += (glyph.vmetric ? -glyph.vmetric[0] : 1 / font.matrix[0]) * advance - spacing * state.direction;
            else x += width + spacing * state.direction;

            if (hidden || middle[0] < state.clip.x0 - 1 || middle[0] > state.clip.x1 + 1 ||
                middle[1] < state.clip.y0 - size || middle[1] > state.clip.y1 + size) continue;
            const string = glyphText(glyph, font);
            if (string === '') continue;
            const code = glyph.originalCharCode;
            if (!font.codes.has(code)) {
                font.codes.set(code, {
                    text: glyph.unicode || '', raw: glyph.unicode === String.fromCharCode(code), // As pdf.js makes it
                    width: glyph.width * font.matrix[0], unread: string === null
                });
            }
            const char = {
                text: string === null ? '\uFFFD' : string, unread: string === null, code, soft: string === '-' && /\u00AD$/.test(glyph.unicode),
                x0: Math.min(x0, x1), x1: Math.max(x0, x1), y: y0 - (x0 - startX) * slope, size, angle, exactAngle, show, order: this.drawn++, font,
                // Letter spacing is part of the letter, so spaced-out letters stay one word
                spaced: Math.max(0, spacing * scale), tracking: spacing * scale,
                // As it looks on white; `solid` is the ink itself, for what stands on another ground
                color: blendOnWhite(solid, Math.max(alpha, MIN_TEXT_OPACITY)), solid,
                faint: alpha < 0.5, bold: font.bold || outlined, italic: font.italic || (slant > 0.15 && slant < 0.6)
            };
            if (isMask) {
                this.maskStack[this.maskStack.length - 1].push(char);
            } else if (invisible) {
                if (string !== ' ') {
                    this.invisible++;
                    char.invisible = true;
                }
                if (state.mode === 7) clipped.push(char);
            } else {
                this.chars.push(char);
            }
        }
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
            this.chars.push({ ...letter, invisible: false, order: this.drawn++, color, solid: color });
        }
        return letters.length > 0;
    }

    /** Read the text of a pattern an area is filled with; one that repeats is only noted, see `repeated` */
    showPattern(box) {
        const [, color, operators, matrix, bbox, xStep, yStep] = this.state.pattern;
        let repeats = false;
        const { stack, state } = this;
        const counts = [this.rules, this.fills, this.backdrops, this.images, this.drawings].map(list => [list, list.length]);
        const letters = this.chars.length;
        const { groupAlpha, clip } = state;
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
        this.state.groupAlpha = groupAlpha * state.alpha;
        if (color) this.state.fill = this.state.stroke = pdfColor(color);
        this.run(operators);
        this.stack = stack;
        this.state = state;
        for (const [list, count] of counts) list.length = count;
        if (this.chars.length === letters) this.missing++;
        // Text all over an area is its background, such as a watermark: in the lines over it, it
        // would stand between their letters
        if (repeats) {
            const text = drawnWords(this.chars.splice(letters)).map(word => word.map(char => char.text).join('')).join(' ');
            if (text !== '' && !this.repeated.includes(text)) this.repeated.push(text);
        }
    }

    clip() { this.pendingClip = true; }
    eoClip() { this.pendingClip = true; }

    constructPath(paint, data, bounds) {
        const state = this.state;
        const operation = this.names.get(paint);
        if (this.visible && bounds && data && data[0] && operation !== 'endPath') this.paintPath(operation, data[0]);
        if (this.pendingClip) {
            this.pendingClip = false;
            if (bounds) state.clip = intersectBoxes(state.clip, mapBox(state.ctm, bounds[0], bounds[1], bounds[2], bounds[3]));
        }
    }

    /**
     * Sort a painted path into lines, filled rectangles and drawings
     * @param {string} operation - The paint operator
     * @param {ArrayLike<number>} data - pdf.js's path: each operator's code, then its coordinates
     */
    paintPath(operation, data) {
        const { ctm, clip, mask } = this.state;
        const strokes = /stroke/i.test(operation);
        const fills = /fill/i.test(operation);
        const alpha = { stroke: this.state.strokeAlpha * this.state.groupAlpha, fill: this.state.alpha * this.state.groupAlpha };
        // Through a soft mask (a blurred shadow) an area's own color isn't what is seen
        const colorOf = part => (mask ? null : blendOnWhite(this.state[part], alpha[part]));
        const color = { stroke: colorOf('stroke'), fill: colorOf('fill') };
        if (fills && !strokes && alpha.fill === 0) return;

        const subpaths = [];
        let current = null;
        for (let i = 0; i < data.length;) {
            const operator = data[i++];
            if (operator === 0) {
                current = { points: [mapPoint(ctm, data[i], data[i + 1])], curved: false, closed: false };
                subpaths.push(current);
                i += 2;
            } else if (operator === 1) {
                if (current) current.points.push(mapPoint(ctm, data[i], data[i + 1]));
                i += 2;
            } else if (operator === 2 || operator === 3) {
                const count = operator === 2 ? 6 : 4;
                for (let k = 0; k < count && current; k += 2) current.points.push(mapPoint(ctm, data[i + k], data[i + k + 1]));
                if (current) current.curved = true;
                i += count;
            } else if (operator === 4) {
                if (current) current.closed = true;
            } else {
                break;
            }
        }

        const shows = fills && (mask || this.state.clipLetters.length > 0 || this.state.pattern);
        const points = shows ? subpaths.flatMap(subpath => subpath.points) : [];
        if (points.length > 0) {
            const box = points.length < 10000 ? boxAround(points) : clip;
            if (this.showThrough(box, blendOnWhite(this.state.fill, alpha.fill))) return;
            if (this.state.pattern) this.showPattern(intersectBoxes(box, clip));
        }

        const width = this.state.lineWidth * Math.sqrt(Math.abs(ctm[0] * ctm[3] - ctm[1] * ctm[2]));
        const rectangles = [];
        for (const { points, curved, closed } of subpaths) {
            if (points.length < 2) continue;
            const box = boxAround(points);
            const isThin = Math.min(boxWidth(box), boxHeight(box)) <= MAX_RULE_THICKNESS;
            const edges = points.map((point, i) => [point, points[i + 1] || (closed || fills ? points[0] : null)]).filter(edge => edge[1]);
            const isSquare = edges.every(([a, b]) => Math.abs(a[0] - b[0]) <= RULE_SLANT || Math.abs(a[1] - b[1]) <= RULE_SLANT);

            if (fills && !strokes && isThin && !(curved && Math.max(boxWidth(box), boxHeight(box)) < 12)) {
                this.addRule(box, color.fill, Math.min(boxWidth(box), boxHeight(box)));
            } else if (curved || !isSquare) {
                this.addDrawing(box, width);
            } else {
                if (fills) rectangles.push(box);
                if (strokes) {
                    for (const [a, b] of edges) this.addRule(boxAround([a, b]), color.stroke, width);
                }
            }
        }
        // One rectangle just inside another in the same path is a frame drawn as an area
        for (const box of rectangles) {
            const inner = rectangles.find(other => other !== box && other.x0 >= box.x0 && other.x1 <= box.x1 &&
                other.y0 >= box.y0 && other.y1 <= box.y1 && other.x0 - box.x0 <= MAX_RULE_THICKNESS &&
                box.x1 - other.x1 <= MAX_RULE_THICKNESS && other.y0 - box.y0 <= MAX_RULE_THICKNESS && box.y1 - other.y1 <= MAX_RULE_THICKNESS);
            const isInner = rectangles.some(other => other !== box && boxArea(other) > boxArea(box) &&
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

    addRule(box, color, thickness) {
        const horizontal = boxWidth(box) >= boxHeight(box);
        const shown = intersectBoxes(box, {
            x0: this.state.clip.x0 - 1, y0: this.state.clip.y0 - 1, x1: this.state.clip.x1 + 1, y1: this.state.clip.y1 + 1
        });
        if (shown.x1 < shown.x0 || shown.y1 < shown.y0) return;
        // White lines, and patterns, aren't ruling
        if (color === null || brightness(color) > 250) return;
        const length = horizontal ? boxWidth(shown) : boxHeight(shown);
        if (length < 1) return;
        const at = horizontal ? (shown.y0 + shown.y1) / 2 : (shown.x0 + shown.x1) / 2;
        this.rules.push({
            horizontal, at, from: horizontal ? shown.x0 : shown.y0, to: horizontal ? shown.x1 : shown.y1,
            thickness: Math.max(thickness, 0.25), color
        });
    }

    addFill(box, color) {
        if (boxWidth(box) < 1 || boxHeight(box) < 1) return;
        if (color === null) this.backdrops.push(box);
        if (color === null || brightness(color) > 250) return;
        this.fills.push({ ...box, color });
    }

    /** A gradient, over all of the clip */
    shadingFill() {
        if (!this.visible || this.state.alpha * this.state.groupAlpha === 0) return;
        if (!this.showThrough(this.state.clip, null)) this.addFill(this.state.clip, null);
    }

    addDrawing(box, width) {
        const shown = intersectBoxes({ x0: box.x0 - width / 2, y0: box.y0 - width / 2, x1: box.x1 + width / 2, y1: box.y1 + width / 2 }, this.state.clip);
        if (shown.x1 <= shown.x0 || shown.y1 <= shown.y0) return;
        this.drawings.push(shown);
    }

    /** A picture fills the unit square of the current matrix */
    addImage(width, height) {
        if (!this.visible || this.state.alpha * this.state.groupAlpha === 0) return;
        const full = mapBox(this.state.ctm, 0, 0, 1, 1);
        if (this.showThrough(full, null)) return;
        const shown = intersectBoxes(full, this.state.clip);
        if (shown.x1 - shown.x0 < 0.5 || shown.y1 - shown.y0 < 0.5) return;
        const sides = [Math.hypot(this.state.ctm[0], this.state.ctm[1]), Math.hypot(this.state.ctm[2], this.state.ctm[3])];
        this.images.push({ ...shown, dpi: Math.max(width / (sides[0] || 1), height / (sides[1] || 1)) * 72 });
    }
    paintImageXObject(id, width, height) { this.addImage(width || 1, height || 1); }
    paintInlineImageXObject(image) { this.addImage((image && image.width) || 1, (image && image.height) || 1); }
    paintImageMaskXObject(image) { this.addImage((image && image.width) || 1, (image && image.height) || 1); }
    paintSolidColorImageMask() {
        // One pixel stretched over an area: a filled rectangle, or a line
        if (!this.visible) return;
        const color = blendOnWhite(this.state.fill, this.state.alpha * this.state.groupAlpha);
        const box = mapBox(this.state.ctm, 0, 0, 1, 1);
        if (this.showThrough(box, color) || color === null) return;
        const thickness = Math.min(boxWidth(box), boxHeight(box));
        if (thickness <= MAX_RULE_THICKNESS) this.addRule(box, color, thickness);
        else this.addFill(intersectBoxes(box, this.state.clip), color);
    }
}

// The operators PdfPageInterpreter follows, by pdf.js's name: only these reach its methods
const PDF_OPERATORS = new Set(['save', 'restore', 'transform', 'paintFormXObjectBegin', 'paintFormXObjectEnd',
    'beginGroup', 'endGroup', 'beginMarkedContent', 'beginMarkedContentProps', 'endMarkedContent', 'beginAnnotation',
    'endAnnotation', 'setLineWidth', 'setFillRGBColor', 'setStrokeRGBColor', 'setFillColorN', 'setStrokeColorN', 'setGState',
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

/** The matrix that turns a page back by an angle around its middle */
function levelingMatrix(skew, { width, height }) {
    const [cos, sin] = [Math.cos(skew * Math.PI / 180), Math.sin(skew * Math.PI / 180)];
    const [x, y] = [width / 2, height / 2];
    return [cos, -sin, sin, cos, x - x * cos - y * sin, y + x * sin - y * cos];
}

/**
 * Read one page: what it draws, turned so its text reads upright, and its annotations
 * @param {Object} library - pdf.js
 * @param {Object} page - pdf.js's page
 * @param {Map<string, Object>} fonts - The document's fonts, by pdf.js's name for them
 * @param {?Object} layers - The document's optional content, or null
 * @returns {Promise<Object>} chars, invisible, missing, rules, fills, images, drawings (see PdfPageInterpreter);
 *   turned: text that doesn't run left to right, one string per line; slanted: how many of its
 *   letters stand askew, not along an edge of the page or in a pale watermark; repeated: text of a
 *   pattern; width, height, rotation; skew: how far the page was turned to level its text, in
 *   degrees clockwise;
 *   annotations: see readPdfAnnotations
 */
async function readPdfPage(library, page, fonts, layers) {
    const operators = await page.getOperatorList({ annotationMode: library.AnnotationMode.ENABLE });
    const interpret = (rotation, skew = 0) => {
        const viewport = page.getViewport({ scale: 1, rotation });
        const base = multiplyMatrix(levelingMatrix(skew, viewport), viewport.transform);
        const interpreter = new PdfPageInterpreter(library, page.commonObjs, viewport, fonts, layers, base);
        interpreter.run(operators);
        return { interpreter, viewport, rotation, skew };
    };

    let result = interpret(page.rotate);
    const quarter = angle => ((Math.round(angle / 90) * 90) % 360 + 360) % 360;
    // A page whose text mostly runs another way (a scan or a sheet printed sideways) is turned to read it
    const counts = new Map();
    for (const { angle } of result.interpreter.chars) counts.set(quarter(angle), (counts.get(quarter(angle)) || 0) + 1);
    const [main, count] = [...counts].sort((a, b) => b[1] - a[1])[0] || [0, 0];
    if (main !== 0 && count > result.interpreter.chars.length * 0.7) {
        result = interpret(((page.rotate - main) % 360 + 360) % 360);
    }

    const skew = commonSkew(result.interpreter.chars);
    if (skew !== 0) result = interpret(result.rotation, skew);

    const { interpreter, viewport, rotation } = result;
    markUnidentified(interpreter.chars);
    const upright = interpreter.chars.filter(char => Math.abs(char.angle) <= 2);
    const turned = new Map();
    for (const char of interpreter.chars) {
        if (Math.abs(char.angle) <= 2) continue;
        const key = `${char.angle} ${Math.round(char.angle % 180 === 90 || char.angle % 180 === -90 ? char.x0 : char.show)}`;
        turned.set(key, (turned.get(key) || '') + char.text);
    }

    const isSlanted = ({ angle, faint, color }) => Math.abs(angle - Math.round(angle / 90) * 90) > 2 && !faint && !(color && brightness(color) > 150);

    return {
        chars: upright,
        slanted: interpreter.chars.filter(isSlanted).length,
        turned: [...turned.values()].map(text => text.replace(/\s+/g, ' ').trim()).filter(Boolean),
        repeated: interpreter.repeated,
        invisible: interpreter.invisible,
        missing: interpreter.missing,
        rules: interpreter.rules,
        fills: interpreter.fills,
        backdrops: interpreter.backdrops,
        images: interpreter.images,
        drawings: interpreter.drawings,
        width: viewport.width,
        height: viewport.height,
        rotation,
        skew,
        annotations: await readPdfAnnotations(page)
    };
}

/**
 * What a page's annotations hold that the UDF can't: links' addresses and remarks
 * @param {Object} page - pdf.js's page
 * @returns {Promise<{links: Array<string>, remarks: Array<string>, unprinted: boolean}>}
 *   unprinted: whether an annotation shows on screen but never prints
 */
async function readPdfAnnotations(page) {
    const result = { links: [], remarks: [], unprinted: false };
    let annotations = [];
    try {
        annotations = await page.getAnnotations();
    } catch (error) {
        // Damaged annotations: the page itself still reads
    }
    for (const annotation of annotations) {
        const { subtype } = annotation;
        if (subtype === 'Link') {
            const address = annotation.unsafeUrl || annotation.url;
            if (address) result.links.push(String(address));
            continue;
        }
        if (REMARK_ANNOTATIONS.includes(subtype)) {
            const text = (annotation.contentsObj && annotation.contentsObj.str) || '';
            // Each remark's popup repeats it
            if (subtype !== 'Popup') result.remarks.push(text.replace(/\s+/g, ' ').trim());
            continue;
        }
        if (!((annotation.annotationFlags || 0) & ANNOTATION_PRINT_FLAG)) result.unprinted = true;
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
 * @param {boolean} options.unprinted - Whether the page has annotations that show but don't print
 * @returns {Promise<string>} A PNG or JPEG, whichever suits it, in Base64
 */
async function renderPdfRegion(library, page, { box, rotation, skew = 0, dpi, whole, rulings, unprinted }) {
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
    try {
        await page.render({
            canvas,
            viewport,
            transform,
            background: '#FFFFFF',
            // Drawn for the screen, pdf.js waits for animation frames, which a tab in the background
            // doesn't get. Only an annotation that never prints needs that.
            intent: unprinted ? 'display' : 'print',
            annotationMode: library.AnnotationMode.ENABLE,
            operationsFilter: whole ? null : (i, { fnArray, argsArray }) => {
                if (fnArray[i] === OPS.showText) return false;
                return rulings || fnArray[i] !== OPS.constructPath || !isRuling(library, argsArray[i]);
            }
        }).promise;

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
 * Whether a constructPath operator paints straight lines and rectangles, which the document's
 * own tables, underlines and shading replace
 */
function isRuling({ OPS }, [paint, data]) {
    if (paint === OPS.endPath || !data || !data[0]) return false;
    const path = data[0];
    if (typeof path.length !== 'number') return false; // Already turned into a Path2D
    let last = null;
    for (let i = 0; i < path.length;) {
        const operator = path[i++];
        if (operator === 4) continue;
        if (operator !== 0 && operator !== 1) return false;
        const point = [path[i], path[i + 1]];
        if (operator === 1 && last && Math.abs(point[0] - last[0]) > RULE_SLANT && Math.abs(point[1] - last[1]) > RULE_SLANT) return false;
        last = point;
        i += 2;
    }
    return true;
}
