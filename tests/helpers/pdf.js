/**
 * Test helpers for PDFs: write small ones in memory, letter by letter where a test needs them, and
 * run the page's own pdf.js on them. The text is synthetic, like the .docx fixtures'.
 */

const path = require('node:path');
const { pathToFileURL } = require('node:url');
const { loadConverter } = require('./index');

const ROOT = path.resolve(__dirname, '..', '..');
const A4 = [595.28, 841.89];

// Every letter is half the font size wide and a space a quarter, so tests can work out positions
const LETTER = 0.5;
const SPACE = 0.25;
const widthOf = (text, size) => Array.from(text).reduce((width, char) => width + (char === ' ' || char === '\u00A0' ? SPACE : LETTER) * size, 0);

// The Turkish letters WinAnsiEncoding lacks, at codes it leaves to others, by their glyph names
const TURKISH = { 'Ğ': [0xD0, 'Gbreve'], 'İ': [0xDD, 'Idotaccent'], 'Ş': [0xDE, 'Scedilla'], 'ğ': [0xF0, 'gbreve'], 'ı': [0xFD, 'dotlessi'], 'ş': [0xFE, 'scedilla'] };
// A few Hebrew and Arabic letters, at codes WinAnsiEncoding has punctuation at
const RIGHT_TO_LEFT = Object.fromEntries(Array.from('אבגדםشركة', (char, i) =>
    [char, [0x82 + i, `uni${char.codePointAt(0).toString(16).toUpperCase().padStart(4, '0')}`]]));
// The hyphen browsers write where they split a word
const HYPHEN = { '\u2010': [0x95, 'uni2010'] };
const FONTS = { T: 'Times-Roman', B: 'Times-Bold', I: 'Times-Italic', H: 'Helvetica' };

const latin1 = text => Buffer.from(text, 'latin1');

/** A string's bytes in the fonts below, as a PDF hex string */
function encode(text) {
    const codes = Array.from(text, char => {
        const named = TURKISH[char] || RIGHT_TO_LEFT[char] || HYPHEN[char];
        if (named) return named[0];
        const code = char.codePointAt(0);
        if (code > 0xFF) throw new Error(`No code for ${char}`);
        return code;
    });
    return `<${codes.map(code => code.toString(16).padStart(2, '0')).join('')}>`;
}

/**
 * One page's content, drawn with y down from the top edge like the parser's own positions
 */
class PdfPage {
    constructor({ size = A4, rotate = 0 } = {}) {
        [this.width, this.height] = size;
        this.rotate = rotate;
        this.operators = [];
        this.annotations = [];
        this.images = [];
        this.pictures = [];
    }

    /** Text whose baseline starts at x, y. `mode` 3 is invisible, as under a scan */
    text(x, y, text, { font = 'T', size = 12, color = null, mode = 0, wordSpacing = 0, angle = 0 } = {}) {
        const [cos, sin] = [Math.cos(angle * Math.PI / 180), Math.sin(angle * Math.PI / 180)].map(value => value.toFixed(5));
        // Each word placed on its own when the spaces are stretched, as word processors do
        this.operators.push(`BT /${font} ${size} Tf ${mode} Tr ${color || '0 0 0'} rg ${wordSpacing} Tw ` +
            `${cos} ${sin} ${-sin} ${cos} ${x} ${this.height - y} Tm ${encode(text)} Tj ET`);
        return this;
    }

    /** Text by its codes, in a font of the test's own (see buildPdf); `state` holds operators to set first */
    codes(x, y, codes, { font = 'C', size = 12, state = '0 g', scale = 1, bytes = 2 } = {}) {
        const hex = codes.map(code => code.toString(16).padStart(bytes * 2, '0')).join('');
        this.operators.push(`q ${state} BT /${font} ${size} Tf ${scale} 0 0 1 ${x} ${this.height - y} Tm <${hex}> Tj ET Q`);
        return this;
    }

    /** Any operators, in the PDF's own coordinates */
    draw(operators) {
        this.operators.push(operators);
        return this;
    }

    /**
     * Words with no space characters, `gap` apart, and letters `spacing` apart: how many programs
     * write condensed, justified or letter-spaced text. `spaces` draws the space characters too
     */
    spread(x, y, text, { gap = 3, spacing = 0, spaces = false, size = 12, ...options } = {}) {
        for (const char of text) {
            if (char !== ' ' || spaces) this.text(x, y, char, { size, ...options });
            x += char === ' ' ? gap : widthOf(char, size) + spacing;
        }
        return this;
    }

    centered(y, text, options = {}) {
        return this.text((this.width - widthOf(text, options.size || 12)) / 2, y, text, options);
    }

    right(x, y, text, options = {}) {
        return this.text(x - widthOf(text, options.size || 12), y, text, options);
    }

    /**
     * A paragraph set in lines between left and right, the way a word processor breaks it
     * @returns {number} The y of the line after it
     */
    paragraph(y, text, { left = 72, right = this.width - 72, indent = 0, hanging = 0, size = 12, leading = size * 1.5, justify = false, font = 'T' } = {}) {
        const lines = [];
        let line = [];
        for (const word of text.split(' ')) {
            const start = left + (lines.length === 0 ? indent : hanging);
            if (line.length > 0 && start + widthOf([...line, word].join(' '), size) > right) {
                lines.push(line);
                line = [];
            }
            line.push(word);
        }
        lines.push(line);
        lines.forEach((words, i) => {
            const start = left + (i === 0 ? indent : hanging);
            const content = words.join(' ');
            const spare = right - start - widthOf(content, size);
            const wordSpacing = justify && i < lines.length - 1 && words.length > 1 ? spare / (words.length - 1) : 0;
            this.text(start, y + i * leading, content, { font, size, wordSpacing });
        });
        return y + lines.length * leading;
    }

    line(x0, y0, x1, y1, width = 0.5) {
        this.operators.push(`0 0 0 RG ${width} w ${x0} ${this.height - y0} m ${x1} ${this.height - y1} l S`);
        return this;
    }

    fill(x0, y0, x1, y1, color) {
        this.operators.push(`${color} rg ${x0} ${this.height - y1} ${x1 - x0} ${y1 - y0} re f`);
        return this;
    }

    /** A ruled table: column edges, row edges, and each row's cell texts */
    table(xs, ys, rows, { size = 12 } = {}) {
        for (const x of xs) this.line(x, ys[0], x, ys[ys.length - 1]);
        for (const y of ys) this.line(xs[0], y, xs[xs.length - 1], y);
        rows.forEach((cells, i) => cells.forEach((text, j) => {
            if (text) this.text(xs[j] + 5, ys[i] + size + 3, text, { size });
        }));
        return this;
    }

    /** A small gray picture drawn in a box */
    image(x0, y0, x1, y1) {
        this.images.push(true);
        this.operators.push(`q ${x1 - x0} 0 0 ${y1 - y0} ${x0} ${this.height - y1} cm /Im Do Q`);
        return this;
    }

    /**
     * A gray picture of its own, drawn in a box
     * @param {Object} options - columns and rows; gray(column, row): 0 to 255; alpha(column, row): how
     *   solid it is there, all of it if left out; isBroken: write data that can't be decoded; isMissing:
     *   draw one the file doesn't hold
     */
    picture(x0, y0, x1, y1, { columns = 60, rows = 80, gray = () => 0, alpha = null, isBroken = false, isMissing = false } = {}) {
        const pixels = value => Buffer.from(Array.from({ length: columns * rows }, (_, i) => value(i % columns, Math.floor(i / columns))));
        this.pictures.push({ columns, rows, isBroken, isMissing, data: pixels(gray), mask: alpha && pixels(alpha) });
        this.operators.push(`q ${x1 - x0} 0 0 ${y1 - y0} ${x0} ${this.height - y1} cm /P${this.pictures.length} Do Q`);
        return this;
    }

    /** Operators as a PDF has them, with y up from the bottom edge */
    raw(operators) {
        this.operators.push(operators);
        return this;
    }

    annotate(dictionary) {
        this.annotations.push(dictionary);
        return this;
    }
}

/** The code a numbered font has for a character: its place in the font, as TrueType fonts have it */
const numberOf = char => (char.codePointAt(0) < 0x7F ? char.codePointAt(0) - 29 : 0x120 + char.codePointAt(0) % 0x80);
const numbersOf = text => Array.from(text, numberOf);

/**
 * A composite font, whose codes only its ToUnicode map says the letters of
 * @param {?Object<number, string>} map - Text by code; null for a font without a map
 * @param {Object} [options]
 * @param {Object<number, number>} [options.widths] - By code, in thousandths; others are 500
 * @param {string} [options.name]
 * @param {string} [options.encoding]
 * @param {string} [options.more] - More entries of the descendant font
 * @returns {{font: string, objects: Object}} For buildPdf
 */
function compositeFont(map, { widths = {}, name = 'Ornek', encoding = '/Identity-H', more = '' } = {}) {
    const hex = (value, length = 4) => value.toString(16).padStart(length, '0');
    const utf16 = text => Array.from({ length: text.length }, (_, i) => hex(text.charCodeAt(i))).join('');
    const rows = Object.entries(map || {}).map(([code, text]) => `<${hex(Number(code))}> <${utf16(text)}>`);
    const cmap = `/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapName /X def /CMapType 2 def ` +
        `1 begincodespacerange <0000> <ffff> endcodespacerange ${rows.length} beginbfchar ${rows.join('\n')} endbfchar endcmap end end`;
    const ordering = encoding === '/Identity-H' || encoding === '/Identity-V' ? '/Registry (Adobe) /Ordering (Identity)' : '/Registry (Adobe) /Ordering (Japan1)';
    return {
        font: `<< /Type /Font /Subtype /Type0 /BaseFont /${name} /Encoding ${encoding} /DescendantFonts [<< /Type /Font /Subtype /CIDFontType2 ` +
            `/BaseFont /${name} /CIDSystemInfo << ${ordering} /Supplement 0 >> /DW 500 /W [${Object.entries(widths).map(([code, width]) => `${code} [${width}]`).join(' ')}] ` +
            `/FontDescriptor << /Type /FontDescriptor /FontName /${name} /Flags 4 /FontBBox [0 -200 1000 800] /ItalicAngle 0 /Ascent 800 /Descent -200 /CapHeight 700 /StemV 80 >> ${more} >>] ` +
            `${map ? `/ToUnicode @${name}Map` : ''} >>`,
        objects: map ? { [`${name}Map`]: { dictionary: '', data: cmap } } : {}
    };
}

/**
 * Write a PDF
 * @param {Array<PdfPage>} pages
 * @param {Object} [options]
 * @param {boolean} [options.misread] - Leave out what says which Turkish letters the codes are
 * @param {boolean} [options.locked] - Encrypt it, so it asks for a password
 * @param {string} [options.catalog] - More entries of the document catalog
 * @param {Object<string, string>} [options.fonts] - More fonts, by the name pages use
 * @param {string} [options.resources] - More entries of every page's resources
 * @param {Object<string, string|{dictionary: string, data: string}>} [options.objects] - More objects,
 *   or streams, by name: `@name` in them, in fonts, resources, annotations or the catalog refers to one, and
 *   pages draw the one named Own with `/Own Do`
 * @returns {Buffer}
 */
function buildPdf(pages, { misread = false, locked = false, catalog = '', fonts: ownFonts = {}, resources = '', objects: ownObjects = {} } = {}) {
    const objects = [];
    const add = body => objects.push(body);
    const stream = (dictionary, data) => Buffer.concat([latin1(`<< ${dictionary} /Length ${data.length} >>\nstream\n`), data, latin1('\nendstream')]);
    const fontIds = {};
    add(''); // The catalog and the page tree, written once their references are known
    add('');
    const widths = Array.from({ length: 224 }, (_, i) => (i === 0 || i === 0xA0 - 32 ? SPACE : LETTER) * 1000).join(' ');
    const differences = [...Object.values(RIGHT_TO_LEFT), ...Object.values(HYPHEN), ...Object.values(TURKISH)].map(([code, name]) => `${code} /${name}`).join(' ');
    for (const [name, base] of Object.entries(FONTS)) {
        const encoding = misread ? '/WinAnsiEncoding' : `<< /Type /Encoding /BaseEncoding /WinAnsiEncoding /Differences [${differences}] >>`;
        fontIds[name] = add(`<< /Type /Font /Subtype /Type1 /BaseFont /${base} /FirstChar 32 /LastChar 255 /Widths [${widths}] /Encoding ${encoding} >>`);
    }
    // Numbered before they are written, as they can refer to each other
    const ownIds = Object.fromEntries(Object.keys(ownObjects).map(name => [name, add('')]));
    const resolve = body => body.replace(/@([\w-]+)/g, (reference, name) => (ownIds[name] ? `${ownIds[name]} 0 R` : reference));
    for (const [name, body] of Object.entries(ownObjects)) {
        objects[ownIds[name] - 1] = typeof body === 'string' ? resolve(body) : stream(resolve(body.dictionary), latin1(body.data));
    }
    for (const [name, body] of Object.entries(ownFonts)) fontIds[name] = add(resolve(body));
    const image = add(stream('/Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceGray /BitsPerComponent 8', Buffer.from([0, 128, 200, 60])));
    const shading = add('<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 600 0] /Extend [true true] ' +
        '/Function << /FunctionType 2 /Domain [0 1] /C0 [0 0 0.5] /C1 [0 0 0.2] /N 1 >> >>');
    const fonts = Object.entries(fontIds).map(([name, id]) => `/${name} ${id} 0 R`).join(' ');
    const kids = pages.map(page => {
        const content = add(stream('', latin1(page.operators.join('\n'))));
        const annotations = page.annotations.map(dictionary => `${add(`<< /Type /Annot ${resolve(dictionary)} >>`)} 0 R`);
        const gray = '/Type /XObject /Subtype /Image /ColorSpace /DeviceGray /BitsPerComponent 8';
        const pictures = page.pictures.map(({ columns, rows, data, mask, isBroken, isMissing }, i) => {
            if (isMissing) return '';
            const size = `/Width ${columns} /Height ${rows}`;
            const solid = mask ? `/SMask ${add(stream(`${gray} ${size}`, mask))} 0 R` : '';
            const body = isBroken ? stream(`${gray} ${size} /Filter /DCTDecode`, latin1('not a picture')) : stream(`${gray} ${size} ${solid}`, data);
            return `/P${i + 1} ${add(body)} 0 R`;
        }).join(' ');
        return add(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${page.width} ${page.height}] /Rotate ${page.rotate} ` +
            `/Resources << /Font << ${fonts} >> /ExtGState << /Pale << /ca 0.1 /CA 0.1 >> >> /XObject << /Im ${image} 0 R ${pictures} ${ownIds.Own ? `/Own ${ownIds.Own} 0 R` : ''} >> /Shading << /Sh ${shading} 0 R >> ${resolve(resources)} >> /Contents ${content} 0 R /Annots [${annotations.join(' ')}] >>`);
    });
    objects[0] = `<< /Type /Catalog /Pages 2 0 R ${resolve(catalog)} >>`;
    objects[1] = `<< /Type /Pages /Kids [${kids.map(id => `${id} 0 R`).join(' ')}] /Count ${kids.length} >>`;
    let trailer = '/Root 1 0 R';
    if (locked) {
        // Keys no password was made for: an empty one doesn't open it
        const id = add(`<< /Filter /Standard /V 1 /R 2 /P -4 /O <${'5a'.repeat(32)}> /U <${'a5'.repeat(32)}> >>`);
        trailer += ` /Encrypt ${id} 0 R /ID [<${'00'.repeat(16)}> <${'00'.repeat(16)}>]`;
    }

    const parts = [latin1('%PDF-1.7\n')];
    let length = parts[0].length;
    const offsets = [];
    objects.forEach((body, i) => {
        const part = Buffer.concat([latin1(`${i + 1} 0 obj\n`), Buffer.isBuffer(body) ? body : latin1(body), latin1('\nendobj\n')]);
        offsets.push(length);
        parts.push(part);
        length += part.length;
    });
    parts.push(latin1(`xref\n0 ${objects.length + 1}\n0000000000 65535 f \n` +
        offsets.map(offset => `${String(offset).padStart(10, '0')} 00000 n \n`).join('') +
        `trailer\n<< /Size ${objects.length + 1} ${trailer} >>\nstartxref\n${length}\n%%EOF\n`));
    return Buffer.concat(parts);
}

/** The page's own copy of pdf.js, loaded the way js/pdf-reader.js does */
function loadLibrary() {
    const load = name => import(pathToFileURL(path.join(ROOT, 'js/vendor/pdfjs', name)).href);
    return Promise.all([load('pdf.min.mjs'), load('pdf.worker.min.mjs')]).then(([library]) => library);
}

// A 1×1 PNG, standing for what a browser would draw: Node has no canvas
const DRAWN = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=';

/**
 * Parse a PDF and generate its UDF
 * @param {Buffer} pdf
 * @param {Object} [options] - PdfParser.parse's options, and drawAs(pageNumber): the data a picture is drawn as
 * @returns {Promise<Object>} { parsed, xml, doc, content, drawn, codes } - drawn: the regions drawn
 *   as pictures; codes: the findings' codes
 */
async function convertPdf(pdf, options) {
    const { PdfParser, UdfGenerator, parseXml } = loadConverter();
    const drawn = [];
    const parser = new PdfParser({
        loadLibrary,
        renderRegion: async (library, page, region) => {
            drawn.push({ page: page.pageNumber, ...region });
            return options && options.drawAs ? options.drawAs(page.pageNumber) : DRAWN;
        }
    });
    const parsed = await parser.parse(pdf, options);
    if (parsed === null) return { parsed };
    const generator = new UdfGenerator();
    await generator.generate(parsed);
    const doc = parseXml(generator.xml);
    return {
        parsed, xml: generator.xml, doc, content: doc.querySelector('content').textContent, drawn,
        codes: Array.from(parsed.findings, finding => finding.code)
    };
}

module.exports = { PdfPage, buildPdf, compositeFont, convertPdf, loadLibrary, numbersOf, numberOf, widthOf };
