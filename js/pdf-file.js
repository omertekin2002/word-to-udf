/**
 * PDF File Module
 * Reads just enough of a PDF's own objects to tell what pdf.js passes over in a damaged file: pages
 * whose content isn't in the file any more, and places in the page tree with no page in them, which
 * stop pdf.js from finding the pages after them; and what the file says of its fonts' letters, where
 * pdf.js gives a guess and doesn't say it is one. js/pdf-reader.js reads what the pages draw.
 *
 * An object is `12 0 obj ... endobj`. Its value is read as a Map for a dictionary, an array, a
 * { number, generation } for a reference to another object, a number, null, or the text it is
 * written as ('/Name', '(text)', 'true').
 */

// The most pages one gap in a page tree is taken for: a damaged count can say anything
const MAX_LOST_PAGES = 5000;
// The most nodes of a page tree looked into to count its pages
const MAX_PAGE_NODES = 100000;
// The most of an object read to find its value, in bytes
const MAX_PDF_VALUE = 4 * 1024 * 1024;
// The most the packed objects of a file are unpacked to, in bytes
const MAX_UNPACKED_BYTES = 64 * 1024 * 1024;

// The most codes read from a font's map to Unicode
const MAX_MAPPED_CODES = 70000;

// The most marked stretches read from a page's content, and the most of a content's text, in bytes
const MAX_CONTENT_MARKS = 100000;
const MAX_CONTENT_TEXT = 32 * 1024 * 1024;
// How deep forms that hold other forms are followed
const MAX_FORM_DEPTH = 12;
// What PDFDocEncoding has at the codes where it isn't Latin-1, from 0x18 and from 0x80 on
const PDF_DOC_LOW = '˘ˇˆ˙˝˛˚˜';
const PDF_DOC_HIGH = '•†‡…—–ƒ⁄‹›−‰„“”‘’‚™\uFB01\uFB02ŁŒŠŸŽıłœšž\0€';

const isPdfSpace = code => code === 32 || code === 10 || code === 13 || code === 9 || code === 12 || code === 0;
const isPdfDigit = code => code >= 48 && code <= 57;
const isPdfReference = value => Boolean(value) && value.number !== undefined;

/** Bytes as text, one character each */
function bytesAsText(bytes) {
    let text = '';
    for (let at = 0; at < bytes.length; at += 8192) text += String.fromCharCode(...bytes.subarray(at, at + 8192));
    return text;
}

const textAsBytes = text => Uint8Array.from(text, char => char.charCodeAt(0));

/** Bytes a PDF stream packs with /FlateDecode, or as many of them as can be read */
async function inflatePdfStream(bytes) {
    if (typeof DecompressionStream === 'undefined') return new Uint8Array(0);
    const { readable, writable } = new DecompressionStream('deflate');
    const writer = writable.getWriter();
    // What is wrong with the data is told by the reading side as well
    writer.write(bytes).catch(() => {});
    writer.close().catch(() => {});
    const reader = readable.getReader();
    const chunks = [];
    let length = 0;
    try {
        for (;;) {
            const { done, value } = await reader.read();
            if (done) break;
            chunks.push(value);
            length += value.length;
            if (length > MAX_UNPACKED_BYTES) break;
        }
    } catch (error) {
        // Damaged, or followed by something else: what came before it stands
    }
    reader.cancel().catch(() => {});
    const result = new Uint8Array(length);
    let at = 0;
    for (const chunk of chunks) {
        result.set(chunk, at);
        at += chunk.length;
    }
    return result;
}

/** The end of a string in brackets that starts at `at`: brackets in it come in pairs, or after a \ */
function pdfStringEnd(text, at) {
    let depth = 0;
    for (let i = at; i < text.length; i++) {
        if (text[i] === '\\') i++;
        else if (text[i] === '(') depth++;
        else if (text[i] === ')' && --depth === 0) return i + 1;
    }
    return text.length;
}

// One word of a PDF's syntax, a string only by its opening bracket. (A zero byte is a space there)
const PDF_TOKEN = /[\s\0]*(?:%[^\r\n]*[\s\0]*)*(<<|>>|\[|\]|\(|<[^<>]*>|\/[^\s\0<>[\](){}/%]*|[^\s\0<>[\](){}/%]+|[^])/;

/** The value a text starts with, see the top of this file; undefined if there is none */
function parsePdfValue(source) {
    const text = source;
    const token = new RegExp(PDF_TOKEN, 'y');
    let at = 0;
    const next = () => {
        token.lastIndex = at;
        const match = token.exec(text);
        if (!match) return undefined;
        at = token.lastIndex;
        if (match[1] !== '(') return match[1];
        const start = at - 1;
        at = pdfStringEnd(text, start);
        return text.slice(start, at);
    };
    // Kept on a list rather than nested calls: a damaged file can open brackets without end
    const open = [];
    for (;;) {
        const word = next();
        if (word === undefined) return undefined;
        let value;
        if (word === '<<' || word === '[') {
            open.push({ isDictionary: word === '<<', items: [] });
            continue;
        } else if (word === '>>' || word === ']') {
            const closed = open.pop();
            if (!closed) return undefined;
            value = closed.items;
            if (closed.isDictionary) {
                value = new Map();
                for (let i = 0; i + 1 < closed.items.length; i += 2) value.set(closed.items[i], closed.items[i + 1]);
            }
        } else if (word === 'null') {
            value = null;
        } else if (word === 'R' && open.length > 0) {
            const { items } = open[open.length - 1];
            const [number, generation] = items.slice(-2);
            if (!Number.isInteger(number) || !Number.isInteger(generation)) continue;
            items.splice(-2);
            value = { number, generation };
        } else {
            value = /^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(word) ? Number(word) : word;
        }
        if (open.length === 0) return value;
        open[open.length - 1].items.push(value);
    }
}

/** The text of a string as a PDF writes it, "(...)" or "<...>"; null for anything else */
function pdfStringText(source) {
    let bytes;
    if (typeof source !== 'string') return null;
    if (source.startsWith('<')) {
        const digits = source.slice(1, -1).replace(/[^\da-f]/gi, '');
        bytes = (digits.length % 2 ? `${digits}0` : digits).replace(/../g, pair => String.fromCharCode(parseInt(pair, 16)));
    } else if (source.startsWith('(')) {
        const named = { n: '\n', r: '\r', t: '\t', b: '\b', f: '\f' };
        bytes = source.slice(1, -1).replace(/\\(?:([0-7]{1,3})|\r\n|([^]))/g, (_, octal, char) => {
            if (octal) return String.fromCharCode(parseInt(octal, 8) & 0xFF);
            return char === undefined || char === '\n' || char === '\r' ? '' : named[char] || char;
        });
    } else {
        return null;
    }
    const encoding = { '\xFE\xFF': 'utf-16be', '\xFF\xFE': 'utf-16le' }[bytes.slice(0, 2)] || (bytes.startsWith('\xEF\xBB\xBF') ? 'utf-8' : '');
    // (Between two escapes stands the text's language)
    if (encoding) return new TextDecoder(encoding).decode(textAsBytes(bytes)).replace(/\x1B[^\x1B]*\x1B/g, '');
    return bytes.replace(/[\x18-\x1F\x80-\xA0]/g, char => {
        const code = char.charCodeAt(0);
        return code < 0x20 ? PDF_DOC_LOW[code - 0x18] : PDF_DOC_HIGH[code - 0x80];
    });
}

/** A value as it is written in a PDF */
function writePdfValue(value) {
    if (value === null) return 'null';
    if (value instanceof Map) return `<< ${[...value].map(([key, entry]) => `${key} ${writePdfValue(entry)}`).join(' ')} >>`;
    if (Array.isArray(value)) return `[${value.map(writePdfValue).join(' ')}]`;
    return isPdfReference(value) ? `${value.number} ${value.generation} R` : String(value);
}

/**
 * The letters a font's map to Unicode (ToUnicode) gives its codes
 * @param {string} text - The map, a small PostScript program
 * @returns {?Map<number, string>} null for a map that builds on another one
 */
function readUnicodeMap(text) {
    if (/\busecmap\b/.test(text)) return null;
    const map = new Map();
    let steps = 0; // A damaged range can be endless and give nothing
    const textOf = hex => {
        const digits = hex.replace(/\s/g, '').padStart(4, '0');
        return String.fromCharCode(...(digits.match(/.{4}/g) || []).map(unit => parseInt(unit, 16)));
    };
    for (const [, kind, body] of text.matchAll(/beginbf(char|range)([^]*?)endbf/g)) {
        if (kind === 'char') {
            for (const [, code, value] of body.matchAll(/<([\da-f\s]+)>\s*<([\da-f\s]*)>/gi)) if (value.trim() !== '') map.set(parseInt(code.replace(/\s/g, ''), 16), textOf(value));
            continue;
        }
        for (const [, first, last, value, list] of body.matchAll(/<([\da-f\s]+)>\s*<([\da-f\s]+)>\s*(?:<([\da-f\s]*)>|\[([^\]]*)\])/gi)) {
            const [from, to] = [first, last].map(code => parseInt(code.replace(/\s/g, ''), 16));
            const values = list === undefined ? null : [...list.matchAll(/<([\da-f\s]*)>/gi)].map(([, one]) => one);
            for (let code = from; code <= to && steps < MAX_MAPPED_CODES; code++, steps++) {
                const start = values ? values[code - from] : value;
                if (start === undefined || start.trim() === '') continue;
                const own = textOf(start);
                // A range counts up in its last letter
                map.set(code, values ? own : own.slice(0, -1) + String.fromCharCode(own.charCodeAt(own.length - 1) + code - from));
            }
        }
    }
    return map;
}

/**
 * The characters a TrueType font's own table (cmap) gives its glyphs
 * @param {string} data - The font file, a character for each byte
 * @returns {Map<number, Set<string>>} By glyph number; empty for a font without such a table
 */
function readGlyphLetters(data) {
    const found = new Map();
    const at16 = at => data.charCodeAt(at) * 256 + data.charCodeAt(at + 1);
    const at32 = at => at16(at) * 65536 + at16(at + 2);
    const add = (glyph, code) => {
        if (!glyph || code > 0x10FFFF) return;
        if (!found.has(glyph)) found.set(glyph, new Set());
        found.get(glyph).add(String.fromCodePoint(code));
    };
    const table = Array.from({ length: Math.min(at16(4) || 0, 100) }, (_, i) => 12 + i * 16).find(at => data.startsWith('cmap', at));
    if (table === undefined) return found;
    const start = at32(table + 8);
    let steps = 0; // Damaged ranges can be endless
    for (let i = 0; i < Math.min(at16(start + 2) || 0, 50); i++) {
        const [platform, encoding] = [at16(start + 4 + i * 8), at16(start + 6 + i * 8)];
        if (!(platform === 0 || (platform === 3 && (encoding === 1 || encoding === 10)))) continue; // Unicode
        const at = start + at32(start + 8 + i * 8);
        if (at16(at) === 4) {
            const size = at16(at + 6); // Two bytes for each segment
            const [ends, starts, deltas, offsets] = [14, 16 + size, 16 + size * 2, 16 + size * 3].map(offset => at + offset);
            for (let k = 0; k < size; k += 2) {
                const [last, delta, offset] = [at16(ends + k), at16(deltas + k), at16(offsets + k)];
                for (let code = at16(starts + k); code <= last && code < 0xFFFF && steps < MAX_MAPPED_CODES; code++, steps++) {
                    const glyph = offset === 0 ? code : at16(offsets + k + offset + (code - at16(starts + k)) * 2);
                    if (glyph) add((glyph + delta) % 65536, code);
                }
            }
        } else if (at16(at) === 12) {
            for (let k = 0; k < Math.min(at32(at + 12) || 0, MAX_MAPPED_CODES); k++) {
                const [first, last, glyph] = [0, 4, 8].map(offset => at32(at + 16 + k * 12 + offset));
                for (let code = first; code <= last && steps < MAX_MAPPED_CODES; code++, steps++) add(glyph + code - first, code);
            }
        }
    }
    return found;
}

class PdfFile {
    /**
     * @param {Uint8Array} bytes - The file
     * @returns {Promise<PdfFile>}
     */
    static async read(bytes) {
        const file = new PdfFile(bytes);
        await file.unpackObjects();
        return file;
    }

    /** Finds every object in the file: a later one with the same number takes an earlier one's place */
    constructor(bytes) {
        this.bytes = bytes;
        this.objects = new Map(); // By number: { at, start, generation }, or { at, text } for a packed one
        for (let at = bytes.indexOf(111); at >= 0; at = bytes.indexOf(111, at + 1)) {
            if (bytes[at + 1] !== 98 || bytes[at + 2] !== 106 || !isPdfSpace(bytes[at - 1])) continue; // "obj"
            const generation = this.numberBefore(at);
            const number = generation && this.numberBefore(generation.at);
            if (number) this.objects.set(number.value, { at: number.at, start: at + 3, generation: generation.value });
        }
    }

    /** The whole number that ends, with space after it, before a place in the file */
    numberBefore(end) {
        let at = end - 1;
        while (at >= 0 && isPdfSpace(this.bytes[at])) at--;
        const last = at;
        while (at >= 0 && isPdfDigit(this.bytes[at])) at--;
        if (at === last || last === end - 1 || last - at > 10) return null;
        return { value: Number(bytesAsText(this.bytes.subarray(at + 1, last + 1))), at: at + 1 };
    }

    /** An object's text up to the end of its value; a stream's data isn't part of it */
    textOf({ start, text }) {
        if (text !== undefined) return text;
        for (let length = 1024; ; length *= 8) {
            const part = bytesAsText(this.bytes.subarray(start, start + length));
            const end = part.search(/endobj|stream[\r\n]/);
            if (end >= 0) return part.slice(0, end);
            if (start + length >= this.bytes.length || length > MAX_PDF_VALUE) return part;
        }
    }

    /** An object's value; undefined when the file doesn't have the object */
    valueOf(reference) {
        const object = this.objects.get(reference.number);
        return object && parsePdfValue(this.textOf(object));
    }

    /** Whether an object is a stream: a dictionary with data after it */
    isStream(reference) {
        const object = this.objects.get(reference.number);
        const end = object.start + this.textOf(object).length;
        return object.text === undefined && bytesAsText(this.bytes.subarray(end, end + 6)) === 'stream';
    }

    /** Find the objects packed together in streams (/ObjStm), as PDF 1.5 and later can hold them */
    async unpackObjects() {
        this.isReadable = true; // Whether every one of them could be unpacked
        const packed = [...this.objects.values()].filter(object => {
            const head = bytesAsText(this.bytes.subarray(object.start, object.start + 300));
            return head.includes('/ObjStm') && /\/Type\s*\/ObjStm\b/.test(this.textOf(object));
        });
        let unpacked = 0;
        for (const object of packed) {
            const dictionary = parsePdfValue(this.textOf(object)) || new Map();
            let [count, first, length] = ['/N', '/First', '/Length'].map(key => dictionary.get(key));
            if (isPdfReference(length)) length = this.valueOf(length);
            let start = object.start + this.textOf(object).length + 'stream'.length;
            if (this.bytes[start] === 13) start++;
            if (this.bytes[start] === 10) start++;
            if (!Number.isInteger(count) || !Number.isInteger(first) || !Number.isInteger(length) || unpacked > MAX_UNPACKED_BYTES) {
                this.isReadable = false;
                continue;
            }
            const data = this.bytes.subarray(start, start + length);
            const text = bytesAsText(dictionary.has('/Filter') ? await inflatePdfStream(data) : data);
            unpacked += text.length;
            const numbers = text.slice(0, first).split(/\s+/).filter(Boolean).map(Number);
            if (numbers.length < count * 2) this.isReadable = false;
            for (let i = 0; i < count && i * 2 + 1 < numbers.length; i++) {
                const [number, from, to] = [numbers[i * 2], numbers[i * 2 + 1], numbers[i * 2 + 3]];
                if (!Number.isInteger(number) || !Number.isInteger(from)) {
                    this.isReadable = false; // Locked, or packed in a way not known here
                    break;
                }
                const known = this.objects.get(number);
                if (known && known.at > object.at) continue;
                this.objects.set(number, { at: object.at, generation: 0, text: text.slice(first + from, to >= from ? first + to : undefined) });
            }
        }
    }

    /**
     * The pages with content the file doesn't hold, all of it or a part. pdf.js reads them as blank.
     * @returns {Set<number>} Their object numbers
     */
    pagesWithLostContent() {
        const lost = new Set();
        // What isn't found may be in what couldn't be unpacked
        if (!this.isReadable) return lost;
        const isMissing = value => (isPdfReference(value) ? !this.objects.has(value.number) : value !== null && typeof value !== 'object');
        for (const [number, object] of this.objects) {
            // Most objects aren't pages: only what looks like one is read
            const text = this.textOf(object);
            if (!text.includes('/Contents') || !/\/Type\s*\/Page(?![A-Za-z])/.test(text)) continue;
            const page = parsePdfValue(text);
            if (!(page instanceof Map) || page.get('/Type') !== '/Page' || !page.has('/Contents')) continue;
            let content = page.get('/Contents');
            const target = isPdfReference(content) ? this.valueOf(content) : null;
            if (Array.isArray(target)) content = target;
            if (Array.isArray(content) ? content.some(isMissing) : isMissing(content)) lost.add(number);
        }
        return lost;
    }

    /** An object's value, or the value itself where it isn't a reference to one */
    resolved(value) {
        return isPdfReference(value) ? this.valueOf(value) : value;
    }

    /**
     * A stream's data, as text once it is read. A copy, so the file itself isn't kept for it.
     * @returns {?function(): Promise<string>} null when the file doesn't have it, or packs it in
     *   another way than /FlateDecode
     */
    streamReader(reference) {
        if (!isPdfReference(reference) || !this.objects.has(reference.number) || !this.isStream(reference)) return null;
        const object = this.objects.get(reference.number);
        const dictionary = this.valueOf(reference);
        if (!(dictionary instanceof Map)) return null;
        const filters = [this.resolved(dictionary.get('/Filter')) || []].flat();
        const length = this.resolved(dictionary.get('/Length'));
        if (filters.length > 1 || (filters.length === 1 && !['/FlateDecode', '/Fl'].includes(filters[0])) || !Number.isInteger(length)) return null;
        let start = object.start + this.textOf(object).length + 'stream'.length;
        if (this.bytes[start] === 13) start++;
        if (this.bytes[start] === 10) start++;
        const data = this.bytes.slice(start, start + length);
        return async () => bytesAsText(filters.length > 0 ? await inflatePdfStream(data) : data);
    }

    /**
     * The marked stretches of a page's content (BMC, BDC), those of the forms it draws included, in the
     * order pdf.js gives them. pdf.js passes on their tags, but not the text they can give for what is
     * drawn in them (ActualText).
     * @param {number} number - The page's object number
     * @returns {Promise<?Array<{tag: string, text: ?string}>>} Without those of layers (/OC); null when
     *   the content can't be read
     */
    async markedContent(number) {
        if (this.isLocked()) return null;
        const entry = (dictionary, key) => (dictionary instanceof Map ? this.resolved(dictionary.get(key)) : undefined);
        const page = this.valueOf({ number });
        let [node, resources] = [page, entry(page, '/Resources')];
        for (let i = 0; i < 50 && node && !resources; i++) {
            node = entry(node, '/Parent');
            resources = entry(node, '/Resources');
        }
        const contents = [entry(page, '/Contents')].flat();
        const target = page instanceof Map ? page.get('/Contents') : null;
        const streams = Array.isArray(contents) && !(contents[0] instanceof Map) ? contents : [target];
        const marks = [];
        let read = 0;
        const unpack = async reference => {
            const reader = this.streamReader(reference);
            const text = reader ? await reader() : null;
            read += text === null ? 0 : text.length;
            return read > MAX_CONTENT_TEXT ? null : text;
        };
        const walkForm = async (reference, outer, depth) => {
            const form = this.resolved(reference);
            if (!(form instanceof Map) || form.get('/Subtype') === '/Image') return true;
            const text = depth < MAX_FORM_DEPTH ? await unpack(reference) : null;
            return text !== null && walk(text, entry(form, '/Resources') || outer, depth + 1);
        };
        const walk = async (text, own, depth) => {
            const token = new RegExp(PDF_TOKEN, 'y');
            const next = () => {
                const match = token.exec(text);
                if (match && match[1] === '(') token.lastIndex = pdfStringEnd(text, token.lastIndex - 1);
                return match ? { word: match[1], start: token.lastIndex - match[1].length } : null;
            };
            // What stands before an operator: only a tag, a name and a dictionary matter here
            let operands = [];
            for (let found = next(); found; found = next()) {
                const { word, start } = found;
                if (word === '<<') {
                    let depthNow = 1;
                    while (depthNow > 0) {
                        const inner = next();
                        if (!inner) return true;
                        depthNow += inner.word === '<<' ? 1 : inner.word === '>>' ? -1 : 0;
                    }
                    operands.push({ from: start, to: token.lastIndex });
                } else if (/^[/<([\]\d.+-]/.test(word)) {
                    operands = [operands[operands.length - 1], word];
                } else {
                    const [before, last] = operands.slice(-2);
                    if (word === 'BMC' || word === 'BDC') {
                        const tag = String(word === 'BMC' ? last : before).slice(1);
                        const properties = typeof last === 'string' ? entry(entry(own, '/Properties'), last) : last && parsePdfValue(text.slice(last.from, last.to));
                        const given = word === 'BDC' ? entry(properties, '/ActualText') : undefined;
                        if (tag !== 'OC') marks.push({ tag, text: pdfStringText(given) });
                        if (marks.length > MAX_CONTENT_MARKS) return false;
                    } else if (word === 'Do') {
                        const objects = entry(own, '/XObject');
                        if (objects instanceof Map && !await walkForm(objects.get(last), own, depth)) return false;
                    } else if (word === 'gs') {
                        // The form a transparency mask is made of is drawn there too
                        const mask = entry(entry(entry(own, '/ExtGState'), last), '/SMask');
                        if (mask instanceof Map && !await walkForm(mask.get('/G'), own, depth)) return false;
                    } else if (word === 'ID') {
                        // A picture's own bytes, up to an EI with the page's operators after it
                        const end = /[\s\0]EI(?=[\s\0]+[\x20-\x7E\s\0]{0,12}|$)/g;
                        end.lastIndex = token.lastIndex;
                        let match = end.exec(text);
                        while (match && /[^\x09-\x0D\x20-\x7E\0]/.test(text.slice(end.lastIndex, end.lastIndex + 16))) match = end.exec(text);
                        if (!match) return true;
                        token.lastIndex = end.lastIndex;
                    }
                    operands = [];
                }
            }
            return true;
        };
        const parts = [];
        for (const reference of streams) {
            const text = await unpack(reference);
            if (text === null) return null;
            parts.push(text);
        }
        return await walk(parts.join('\n'), resources, 0) ? marks : null;
    }

    /**
     * What the file says of the letters of its fonts
     * @returns {Map<string, Array<Object>>} By kind and name, as in 'composite ABCDEF+Arial' or
     *   'simple Arial', each font of that name: hasEncoding; isSymbolic; type, as in '/TrueType';
     *   hasMap, and readMap(), which gives its map to Unicode, or null if that can't be read;
     *   readGlyphs(), which gives the letters the embedded font has for its codes (see readGlyphLetters),
     *   or null where they aren't its glyphs' numbers. Empty for a locked file, whose names and maps are
     *   locked too.
     */
    fonts() {
        const fonts = new Map();
        const candidates = [...this.objects.values()].map(object => this.textOf(object)).filter(text => text.includes('/BaseFont') && /\/Type\s*\/Font(?![A-Za-z])/.test(text));
        if (candidates.length === 0 || this.isLocked()) return fonts;
        for (const text of candidates) {
            const font = parsePdfValue(text);
            const type = font instanceof Map ? font.get('/Subtype') : '';
            if (!type || /^\/CIDFont/.test(type)) continue;
            const isComposite = type === '/Type0';
            const [descendant] = isComposite ? [this.resolved(font.get('/DescendantFonts'))].flat().map(value => this.resolved(value)) : [font];
            const descriptor = descendant instanceof Map ? this.resolved(descendant.get('/FontDescriptor')) : null;
            const own = descriptor instanceof Map ? descriptor : new Map();
            const map = font.get('/ToUnicode');
            const read = this.streamReader(map);
            let known;
            const isByGlyph = isComposite && font.get('/Encoding') === '/Identity-H' && descendant instanceof Map &&
                [undefined, '/Identity'].includes(this.resolved(descendant.get('/CIDToGIDMap')));
            const readFont = isByGlyph ? this.streamReader(own.get('/FontFile2')) : null;
            const entry = {
                type, hasEncoding: font.has('/Encoding'), isSymbolic: (Number(own.get('/Flags')) & 4) !== 0, hasMap: Boolean(map),
                readMap: () => {
                    known = known || (read ? read().then(readUnicodeMap) : Promise.resolve(null));
                    return known;
                },
                readGlyphs: async () => (readFont ? readGlyphLetters(await readFont()) : null)
            };
            // pdf.js calls a font by its descriptor's name, or by its own where that has none
            const names = [font.get('/BaseFont'), own.get('/FontName'), descendant instanceof Map ? descendant.get('/BaseFont') : null];
            for (const name of new Set(names.filter(value => typeof value === 'string'))) {
                const key = `${isComposite ? 'composite' : 'simple'} ${name.slice(1).replace(/#([\da-f]{2})/gi, (_, code) => String.fromCharCode(parseInt(code, 16)))}`;
                if (!fonts.has(key)) fonts.set(key, []);
                fonts.get(key).push(entry);
            }
        }
        return fonts;
    }

    /**
     * A copy of the file with an empty page in each place of its page tree that holds none, so the pages
     * after it can be read. The change is appended, as PDF programs save one, and nothing else is touched.
     * @returns {?{bytes: Uint8Array, added: Set<number>}} added: the empty pages' object numbers; null
     *   when no such place is found, or the file is locked or holds another PDF, whose objects can't
     *   be told from its own
     */
    withPagesFilled() {
        const tables = [...bytesAsText(this.bytes.subarray(-2048)).matchAll(/startxref\s+(\d+)/g)];
        const trailers = this.trailers();
        const root = trailers.map(trailer => trailer.get('/Root')).filter(isPdfReference).pop();
        const header = this.find('%PDF-', 0);
        if (!root || trailers.some(trailer => trailer.has('/Encrypt')) || (header >= 0 && this.find('%PDF-', header + 1) >= 0)) return null;
        const catalog = this.valueOf(root);
        const pages = catalog instanceof Map && catalog.get('/Pages');
        if (!isPdfReference(pages)) return null;

        const written = new Map(); // The objects to append, by number
        const added = new Set();
        let highest = 0;
        for (const number of this.objects.keys()) highest = Math.max(highest, number);
        const visited = new Set();
        const childrenOf = node => {
            const kids = node.get('/Kids');
            return isPdfReference(kids) ? this.valueOf(kids) : kids;
        };
        // The nodes to look into, each with the page tree's node it was found in
        const nodes = [pages];
        for (let i = 0; i < nodes.length; i++) {
            const node = this.valueOf(nodes[i]);
            const kids = node instanceof Map && childrenOf(node);
            if (!Array.isArray(kids) || visited.has(nodes[i].number)) continue;
            visited.add(nodes[i].number);
            let known = 0;
            const checked = kids.map(kid => {
                const value = isPdfReference(kid) && !visited.has(kid.number) ? this.valueOf(kid) : null;
                if (!(value instanceof Map) || this.isStream(kid)) return null;
                if (value.has('/Kids')) nodes.push(kid);
                known += value.has('/Kids') ? Math.max(0, Number(value.get('/Count')) || 0) : 1;
                return kid;
            });
            const holes = checked.filter(kid => kid === null).length;
            if (holes === 0) continue;
            // One hole can be a whole branch of the tree: the count says how many pages it had
            const missing = holes === 1 ? Number(node.get('/Count')) - known : holes;
            const size = missing > 1 && missing <= MAX_LOST_PAGES ? missing : 1;
            const filled = checked.flatMap(kid => {
                if (kid !== null) return [kid];
                return Array.from({ length: holes === 1 ? size : 1 }, () => {
                    written.set(++highest, writePdfValue(new Map([['/Type', '/Page'], ['/Parent', nodes[i]], ['/MediaBox', [0, 0, 595, 842]], ['/Resources', new Map()]])));
                    added.add(highest);
                    return { number: highest, generation: 0 };
                });
            });
            written.set(nodes[i].number, writePdfValue(new Map([...node, ['/Kids', filled], ['/Count', known + filled.length - (kids.length - holes)]])));
        }
        if (added.size === 0) return null;
        return { bytes: this.append(written, root, tables.length > 0 ? Number(tables[tables.length - 1][1]) : null, Math.max(0, header)), added };
    }

    /**
     * How many different pages the page tree holds, whatever number it gives
     * @returns {number} 0 when that can't be told: see withPagesFilled
     */
    pageCount() {
        const root = this.trailers().map(trailer => trailer.get('/Root')).filter(isPdfReference).pop();
        const header = this.find('%PDF-', 0);
        if (!root || this.isLocked() || (header >= 0 && this.find('%PDF-', header + 1) >= 0)) return 0;
        const catalog = this.valueOf(root);
        const nodes = [catalog instanceof Map ? catalog.get('/Pages') : null].filter(isPdfReference);
        const visited = new Set();
        let count = 0;
        for (let i = 0; i < nodes.length && i < MAX_PAGE_NODES; i++) {
            if (visited.has(nodes[i].number)) continue;
            visited.add(nodes[i].number);
            const node = this.valueOf(nodes[i]);
            if (!(node instanceof Map)) continue;
            const kids = this.resolved(node.get('/Kids'));
            if (Array.isArray(kids)) nodes.push(...kids.slice(0, MAX_PAGE_NODES).filter(isPdfReference));
            else if (node.get('/Type') === '/Page') count++;
        }
        return count;
    }

    /** Whether the file is encrypted, so its strings and streams can't be read here */
    isLocked() {
        if (this.locked === undefined) this.locked = this.trailers().some(trailer => trailer.has('/Encrypt'));
        return this.locked;
    }

    /** The file's trailers, from the first to the last: dictionaries after `trailer`, or of xref streams */
    trailers() {
        const found = [];
        for (let at = this.find('trailer', 0); at >= 0; at = this.find('trailer', at + 1)) {
            found.push({ at, value: parsePdfValue(this.textOf({ start: at + 'trailer'.length })) });
        }
        for (const object of this.objects.values()) {
            if (object.text !== undefined) continue;
            const head = bytesAsText(this.bytes.subarray(object.start, object.start + 1024));
            if (/\/Type\s*\/XRef\b/.test(head)) found.push({ at: object.at, value: parsePdfValue(this.textOf(object)) });
        }
        return found.sort((a, b) => a.at - b.at).map(({ value }) => value).filter(value => value instanceof Map);
    }

    /** Where a word next stands in the file, or -1 */
    find(word, from) {
        const codes = textAsBytes(word);
        for (let at = this.bytes.indexOf(codes[0], from); at >= 0; at = this.bytes.indexOf(codes[0], at + 1)) {
            if (codes.every((code, i) => this.bytes[at + i] === code)) return at;
        }
        return -1;
    }

    /**
     * The file with more objects after its end, and a table that says where they are
     * @param {Map<number, string>} written - The objects, by number
     * @param {?number} previous - Where the file's own table is, if it says
     * @param {number} start - Where the PDF begins in the file, from which such places are counted
     */
    append(written, root, previous, start) {
        const numbers = [...written.keys()].sort((a, b) => a - b);
        let text = '\n';
        const place = () => this.bytes.length - start + text.length;
        const rows = numbers.map(number => {
            const generation = this.objects.has(number) ? this.objects.get(number).generation : 0;
            const row = `${number} 1\n${String(place()).padStart(10, '0')} ${String(generation).padStart(5, '0')} n \n`;
            text += `${number} ${generation} obj\n${written.get(number)}\nendobj\n`;
            return row;
        });
        const table = place();
        const more = previous === null ? '' : ` /Prev ${previous}`;
        text += `xref\n${rows.join('')}trailer\n<< /Size ${numbers[numbers.length - 1] + 1} /Root ${writePdfValue(root)}${more} >>\nstartxref\n${table}\n%%EOF\n`;
        const result = new Uint8Array(this.bytes.length + text.length);
        result.set(this.bytes);
        result.set(textAsBytes(text), this.bytes.length);
        return result;
    }
}
