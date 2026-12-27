/**
 * PDF Parser Module
 * Rebuilds a document from a PDF for UdfGenerator, in the shape DocxParser gives it.
 *
 * A PDF holds no paragraphs, tables or headers: only letters, lines and pictures at positions on
 * each page (js/pdf-reader.js reads those). This works out the rest. Letters on one baseline make
 * a line; lines make a paragraph while each breaks only because the next word didn't fit; ruled
 * boxes make tables; lines repeated at the top or bottom of the pages make the header and footer.
 * A page with no text of its own (a scan), or whose letters can't be read, is written as a picture.
 *
 * Everything below is in points, measured from the page's top left corner with y down. A line's y
 * is its baseline.
 */

// What a PDF failure is called in the console; app.js has the message for each code
const PDF_FAILURES = {
    pdfCorrupt: 'The PDF is damaged or is not a PDF',
    pdfEncrypted: 'The PDF opens only with a password',
    pdfLibrary: 'The PDF reader could not be loaded',
    pdfTooLarge: 'The PDF is too large to convert in the browser'
};

// The largest PDF read, and the most picture data (as Base64) written, in bytes
const MAX_PDF_BYTES = 200 * 1024 * 1024;
const MAX_PDF_PICTURE_BYTES = 200 * 1024 * 1024;

// The notes a PDF conversion can have, in the order they are listed within a tier (see app.js)
const PDF_FINDING_CODES = ['pdfXfaForm', 'pdfLostPages', 'pdfLostPictures', 'pdfCoveredText', 'pdfScannedPages', 'pdfUnreadableText', 'pdfFigureText', 'pdfSymbols', 'pdfTurkishLetters', 'pdfSignature',
    'pdfPageNumbers', 'pdfRotatedText', 'pdfDrawings', 'pdfComments', 'pdfAttachments', 'pdfLinks', 'pdfHyphenation',
    'pdfLayout', 'pdfHeadersFooters', 'pdfFootnotes', 'pdfColumns', 'pdfPageSetup', 'pdfPicturePlacement',
    'pdfFonts'];

// Turkish letters as they come out of a font that names them by their Windows-1254 codes but is
// read as Windows-1252: the six letters the two code pages differ in
const MISREAD_TURKISH = { 'Ð': 'Ğ', 'Ý': 'İ', 'Þ': 'Ş', 'ð': 'ğ', 'ý': 'ı', 'þ': 'ş' };
// Words that show a document is in Turkish, once those letters are put right
const TURKISH_WORDS = new Set(['ve', 'bir', 'bu', 'ile', 'için', 'olan', 'olarak', 'şirket', 'şirketi', 'tarihli', 'tarihinde', 'sayılı',
    'davacı', 'davalı', 'vekili', 'müvekkil', 'dava', 'davanın', 'karar', 'mahkemesi', 'hukuk', 'kanunu', 'kanun', 'madde', 'maddesi', 'dilekçe',
    'dilekçesi', 'adres', 'adresi', 'sözleşme', 'sözleşmesi', 'sayın', 'müdürlüğü', 'türk', 'türkiye', 'açıklamalar', 'sonuç', 'talep', 'nedeniyle']);
// Letters with accents Turkish doesn't use (it has â, î and û in a few words)
const FOREIGN_LETTER = /[áéíóúæœøåäëïñãõàèìòùêôßÁÉÍÓÚÆŒØÅÄËÏÑÃÕÀÈÌÒÙÊÔ]/;

// A single line's height, as a multiple of the font size: Times New Roman's and Arial's
const SINGLE_LINE = 1.15;
// The font size and margins (2.5 cm) of a document that gives nothing to measure
const DEFAULT_PDF_FONT_SIZE = 12;
const DEFAULT_PDF_MARGIN = 70.9;
// The least margin written, and the most: a short last page says little about the bottom margin
const MIN_PDF_MARGIN = 20;
const MAX_PDF_VERTICAL_MARGIN = 113.4;

// How close two positions are to count as the same, in points
const SAME_POSITION = 2;
// How far a table's lines may miss each other and still meet, in points
const RULE_JOIN = 3;
// Letters and digits a scanned page may still show (a stamp, a page number) before it counts as text
const MAX_SCAN_LETTERS = 60;
// The share of a large picture that has to be writing of its own for the page to be a scan
const MIN_SCAN_DETAIL = 0.015;
// The same for writing too faint to be told from a watermark otherwise, and the lines of text on a
// page from which on it is typed rather than printed over a scan
const MIN_FAINT_DETAIL = 0.1;
const MIN_BODY_ROWS = 6;
// More separate small drawings than this on a page without text are its text, drawn as shapes
const MAX_SEPARATE_DRAWINGS = 12;
// The share of a page's letters that can't be read before the page is written as a picture
const MAX_UNREAD_SHARE = 0.1;
// The most empty lines written for one gap; a larger one is written as space above
const MAX_EMPTY_LINES = 12;

// How a list item starts: a bullet, or a number or letter with its punctuation
const LIST_MARKER = /^(?:[-–—•●○▪■□◆◦➢➤✓✔☐☑☒*·⋅❖]|\(?(?:\d{1,3}|[a-zçğıöşü]|[ivxlc]{1,6}|[IVXLC]{1,6}|[A-ZÇĞİÖŞÜ])[.)]|\d{1,3}(?:\.\d{1,3}){1,4}\.?|\d{1,3}[-–]\)?|\(\d{1,3}\))$/;
// A line that holds nothing but a page number, on its own or as "Sayfa 1 / 5" or "Page 1 of 5"
const PAGE_NUMBER = /^[\s\-–—.|]*(?:(?:sayfa|syf|s|page|p)\.?\s*(?:no)?\s*[:.]?\s*)?(\d{1,4})(?:\s*(?:\/|\||-|of|den|dan)\s*\d{1,4})?[\s\-–—.|]*$/i;

/**
 * An Error for a PDF failure the app explains to the user
 * @param {string} code - A PDF_FAILURES key
 * @returns {Error}
 */
function pdfFailure(code) {
    const error = new Error(PDF_FAILURES[code]);
    error.code = code;
    return error;
}

const sum = values => values.reduce((total, value) => total + value, 0);

function median(values) {
    if (values.length === 0) return 0;
    const sorted = [...values].sort((a, b) => a - b);
    return sorted[Math.floor(sorted.length / 2)];
}

/**
 * The value most of the weight gathers around: values within `tolerance` count together
 * @param {Array<[number, number]>} entries - [value, weight] pairs
 * @param {number} tolerance
 * @returns {{value: number, weight: number}} The heaviest group's middle value
 */
function heaviestGroup(entries, tolerance) {
    const sorted = [...entries].sort((a, b) => a[0] - b[0]);
    let best = { value: 0, weight: 0 };
    for (let from = 0, to = 0, weight = 0; from < sorted.length; from++) {
        while (to < sorted.length && sorted[to][0] - sorted[from][0] <= tolerance) weight += sorted[to++][1];
        if (weight > best.weight) best = { value: median(sorted.slice(from, to).map(entry => entry[0])), weight };
        weight -= sorted[from][1];
    }
    return best;
}

/** Positions in order, those within `tolerance` of the one before taken together as their mean */
function clusterPositions(values, tolerance) {
    const clusters = [];
    for (const value of [...values].sort((a, b) => a - b)) {
        const last = clusters[clusters.length - 1];
        if (last && value - last[last.length - 1] <= tolerance) last.push(value);
        else clusters.push([value]);
    }
    return clusters.map(cluster => sum(cluster) / cluster.length);
}

/** A size or position rounded to half a point */
const halfPoint = value => Math.round(value * 2) / 2;

/** A short piece of document text to show in a note */
function pdfExample(text) {
    const flat = text.replace(/\uFFFC/g, ' ').replace(/\s+/g, ' ').trim();
    return flat.length > MAX_EXAMPLE_LENGTH ? `${flat.slice(0, MAX_EXAMPLE_LENGTH - 1).trimEnd()}…` : flat;
}

class PdfParser {
    /**
     * @param {Object} [options]
     * @param {function(): Promise<Object>} [options.loadLibrary] - Loads pdf.js; tests give their own
     * @param {function(Object, Object, Object): Promise<string>} [options.renderRegion] - Draws part of a
     *   page as a picture (see renderPdfRegion); tests give their own
     */
    constructor({ loadLibrary = loadPdfLibrary, renderRegion = renderPdfRegion } = {}) {
        this.loadLibrary = loadLibrary;
        this.renderRegion = renderRegion;
        this.findings = new Map();
        this.pictureBytes = 0;
    }

    /**
     * Read a PDF into the document UdfGenerator writes
     * @param {Blob|Uint8Array} file - A browser File, or a Buffer in the tests
     * @param {Object} [options]
     * @param {function(number, number)} [options.onPage] - Told the page about to be read, and how many there are
     * @param {function(): boolean} [options.isCancelled] - Whether to stop: the file was removed
     * @returns {Promise<?Object>} The document (see DocxParser.parse), or null once cancelled
     */
    async parse(file, { onPage = () => {}, isCancelled = () => false } = {}) {
        this.findings = new Map();
        this.pictureBytes = 0;
        if (file.size > MAX_PDF_BYTES || file.length > MAX_PDF_BYTES) throw pdfFailure('pdfTooLarge');
        const buffer = typeof file.arrayBuffer === 'function' ? await file.arrayBuffer() : file;
        // A copy: pdf.js takes the bytes over, and the receipt still needs the file's own
        const bytes = Uint8Array.from(new Uint8Array(buffer.buffer || buffer, buffer.byteOffset || 0, buffer.byteLength));
        const signed = this.hasSignature(bytes);

        const library = await this.loadLibrary().catch(error => {
            console.error('PDF reader:', error);
            throw pdfFailure('pdfLibrary');
        });
        const task = library.getDocument(pdfOpenOptions(bytes));
        try {
            const pdf = await this.open(task, library);
            const layers = await pdf.getOptionalContentConfig().catch(() => null);
            const attachments = await pdf.getAttachments().catch(() => null);
            for (const [, { filename }] of attachments instanceof Map ? attachments : Object.entries(attachments || {})) {
                this.addFinding('pdfAttachments', filename || '');
            }
            // A form that only Adobe Reader builds from its own data: the pages just say to wait
            const { info = {} } = await pdf.getMetadata().catch(() => ({})) || {};
            if (info.IsXFAPresent && !info.IsAcroFormPresent) this.addFinding('pdfXfaForm');
            const fonts = new Map();
            const pages = [];
            for (let number = 1; number <= pdf.numPages; number++) {
                if (isCancelled()) return null;
                onPage(number, pdf.numPages);
                // Let the browser paint and take clicks between pages
                await new Promise(resolve => setTimeout(resolve, 0));
                pages.push(await this.readPage(library, pdf, number, fonts, layers));
            }
            if (isCancelled()) return null;
            if (pages.every(page => page.lost)) throw pdfFailure('pdfCorrupt');
            return this.buildDocument(pages, signed);
        } finally {
            await task.destroy();
        }
    }

    async open(task, library) {
        try {
            return await task.promise;
        } catch (error) {
            if (error instanceof library.PasswordException || (error && error.name === 'PasswordException')) throw pdfFailure('pdfEncrypted');
            if (error && ['InvalidPDFException', 'FormatError', 'UnknownErrorException', 'XRefParseException'].includes(error.name)) {
                throw pdfFailure('pdfCorrupt');
            }
            throw error;
        }
    }

    /** Whether the file is digitally signed: a signature covers the bytes its /ByteRange names */
    hasSignature(bytes) {
        const pattern = Array.from('/ByteRange', char => char.charCodeAt(0));
        for (let at = bytes.indexOf(pattern[0]); at >= 0; at = bytes.indexOf(pattern[0], at + 1)) {
            if (pattern.every((code, i) => bytes[at + i] === code)) return true;
        }
        return false;
    }

    /**
     * Record one occurrence of something the conversion dropped, changed or guessed
     * @param {string} code - A PDF_FINDING_CODES value
     * @param {string} [example] - A piece of the document's text, or a name
     * @param {?number} [page] - The page it is on, from 1
     */
    addFinding(code, example = '', page = null) {
        if (!this.findings.has(code)) this.findings.set(code, { code, count: 0, examples: [], occurrences: [] });
        const finding = this.findings.get(code);
        const text = pdfExample(example);
        finding.count++;
        if (text && finding.examples.length < MAX_FINDING_EXAMPLES && !finding.examples.includes(text)) finding.examples.push(text);
        const location = page === null ? { kind: 'document' } : { kind: 'page', page };
        if (finding.occurrences.length < MAX_FINDING_OCCURRENCES &&
            !finding.occurrences.some(entry => entry.example === text && entry.location.page === location.page)) {
            finding.occurrences.push({ example: text, location });
        }
    }

    // ---- Reading pages -------------------------------------------------------------------------

    /**
     * Read a page, and draw its pictures while pdf.js still holds it
     * @returns {Promise<Object>} What readPdfPage gives, plus number, pictures, and picture for a
     *   page written as one
     */
    async readPage(library, pdf, number, fonts, layers) {
        let source = null;
        let page;
        try {
            source = await pdf.getPage(number);
            page = await readPdfPage(library, source, fonts, layers);
        } catch (error) {
            // One damaged page shouldn't lose the others, but it must not go missing unnoticed either
            if (number === 1 && pdf.numPages === 1) throw pdfFailure('pdfCorrupt');
            this.addFinding('pdfLostPages', '', number);
            return { number, chars: [], rules: [], fills: [], pictures: [], width: 595.3, height: 841.9, lost: true };
        }
        page.number = number;
        page.pictures = [];
        for (const address of page.annotations.links) this.addFinding('pdfLinks', address, number);
        for (const remark of page.annotations.remarks) this.addFinding('pdfComments', remark, number);

        const letters = page.chars.filter(char => char.text !== ' ');
        const unread = letters.filter(char => char.unread).length;
        const pageBox = { x0: 0, y0: 0, x1: page.width, y1: page.height };
        const draw = (box, dpi, parts) => this.drawPicture(library, source, page, box, dpi, parts);
        const lostArea = Math.max(0, ...mergeTouchingBoxes(page.lost, 1).map(boxArea)) / boxArea(pageBox);
        if (lostArea > 0.5 && letters.length === 0 && page.images.length === 0 && page.drawings.length === 0) {
            this.addFinding('pdfLostPages', '', number);
            return { ...page, chars: [], lost: true };
        }

        let kind = this.isScan(page, letters) ? 'pdfScannedPages' : null;
        if (!kind && unread > 0 && unread / letters.length > MAX_UNREAD_SHARE) kind = 'pdfUnreadableText';
        let pictures = [];
        if (!kind) {
            page.chars = page.chars.filter(char => !char.unread);
            this.takeBars(page);
            takeCheckBoxes(page);
            const { kept, left, text, isDrawing } = this.picturesToKeep(page);
            if (isDrawing) {
                kind = isDrawing;
            } else {
                pictures = kept;
                for (let i = 0; i < left; i++) this.addFinding('pdfDrawings', '', number);
                for (const label of text) this.addFinding('pdfFigureText', label, number);
            }
        }
        if (kind) {
            this.addFinding(kind, '', number);
            page.picture = { ...pageBox, data: await draw(pageBox, this.pageDpi(page), { whole: true, isPage: true }) };
        } else {
            for (let i = 0; i < unread; i++) this.addFinding('pdfSymbols', '', number);
            for (let i = 0; i < page.lost.length; i++) this.addFinding('pdfLostPictures', '', number);
            for (const text of page.turned) this.addFinding('pdfRotatedText', text, number);
            for (const { box, dpi, rulings, whole } of pictures) {
                const data = await draw(box, dpi, { rulings, whole });
                if (data !== null) page.pictures.push({ x0: box.x0, y0: box.y0, x1: box.x1, y1: box.y1, data, outlines: outlinesOf(box) });
            }
            this.placeBars(page);
            this.placeSmallPictures(page);
        }
        // Only where they are matters from here on, not their pixels and lines
        page.images = [...page.images, ...page.lost];
        for (const name of ['images', 'drawings']) page[name] = page[name].map(({ x0, y0, x1, y1, order }) => ({ x0, y0, x1, y1, order }));
        page.shapes = [];
        page.detail = null;
        page.lost = false;
        source.cleanup();
        return page;
    }

    /**
     * Whether a page is a scan: a picture fills it, and it has next to no text of its own. What is
     * printed over a scan later (a registry stamp, a verification line, a form's values) can be
     * longer than that, but the picture then still shows writing where that text isn't. One that
     * doesn't is a letterhead or a background.
     */
    isScan(page, letters) {
        const box = mergeTouchingBoxes(page.images, 1).sort((a, b) => boxArea(b) - boxArea(a))[0];
        if (!box || boxArea(box) <= page.width * page.height * 0.5) return letters.length === 0 && page.invisible > 0;
        if (letters.length <= MAX_SCAN_LETTERS || page.invisible > letters.length) return true;
        const outside = letters.length - lettersInBox(page, box).length;
        return outside <= MAX_SCAN_LETTERS && this.holdsWriting(page, box);
    }

    /**
     * Whether a large picture under text is a page of writing, not a letterhead or a background. Faint
     * writing counts too where only a few lines stand on it, but there has to be more of it: a pale
     * emblem has some edges as well.
     */
    holdsWriting(page, box) {
        // Asked twice of most pages, and slow to find out
        const known = page.detail && page.detail.of === box.parts[0] ? page.detail : { of: box.parts[0], ...ownDetail(page, box.parts, box) };
        page.detail = known;
        return known.dark >= MIN_SCAN_DETAIL || (known.faint >= MIN_FAINT_DETAIL && rowsOf(lettersInBox(page, box)) < MIN_BODY_ROWS);
    }

    /**
     * The resolution to draw a whole page at: for the size it is shown at. A photo whose page is measured
     * in its pixels is much larger than paper, and gets no more pixels than it has.
     */
    pageDpi(page) {
        const paper = page.width > page.height ? [A4_POINTS[1], A4_POINTS[0]] : A4_POINTS;
        const shown = Math.min(1, (paper[0] - 2 * MIN_PDF_MARGIN) / page.width, (paper[1] - 2 * MIN_PDF_MARGIN) / page.height);
        const isPicture = page.images.length > 0 && page.chars.length + page.drawings.length + page.fills.length + page.rules.length === 0;
        // A4 itself is a little larger than what fits inside its margins
        const dpi = PAGE_PICTURE_DPI * (shown > 0.9 ? 1 : shown);
        return isPicture && shown < 0.9 ? Math.min(dpi, Math.max(...page.images.map(image => image.dpi))) : dpi;
    }

    /**
     * A picture's data, counted against the most a document may hold
     * @param {{whole: boolean, rulings: boolean, isPage: boolean}} parts - Whether to draw everything
     *   in the box, or its straight lines and rectangles along with its pictures and curves; and
     *   whether it is a whole page
     * @returns {Promise<?string>} null if nothing shows there
     */
    async drawPicture(library, source, page, box, dpi, { whole = false, rulings = false, isPage = false }) {
        const inches = Math.max(boxWidth(box), boxHeight(box)) / 72;
        const limited = isPage ? dpi : Math.min(dpi, PICTURE_MAX_PIXELS / inches);
        const data = await this.renderRegion(library, source, {
            box: { x0: box.x0, y0: box.y0, x1: box.x1, y1: box.y1 }, dpi: limited, whole, rulings, isPage,
            written: whole || rulings ? new Set() : this.writtenPaths(page, box),
            rotation: page.rotation, icons: page.annotations.icons, unprinted: page.annotations.unprinted
        });
        if (data === null) return null;
        this.pictureBytes += data.length;
        if (this.pictureBytes > MAX_PDF_PICTURE_BYTES) throw pdfFailure('pdfTooLarge');
        return data;
    }

    /**
     * The lines through a picture's place that aren't its own: a table's borders, and those that go
     * on past it. Areas are never left out: one can lie behind the picture, or cover part of it. Nor
     * are lines side by side without a gap: they were drawn to hide what is under them.
     * @returns {Set<string>} See PdfPageInterpreter.pathKey
     */
    writtenPaths(page, box) {
        const areas = new Set(page.fills.map(fill => fill.path));
        const own = growBox(box, 3);
        const inTables = new Set(this.tablesOf(page).flatMap(table => [...table.rules]));
        const isCrossing = rule => boxesTouch(ruleBox(rule), box);
        const hiding = new Set();
        for (const isAcross of [true, false]) {
            const sorted = page.rules.filter(rule => rule.horizontal === isAcross && isCrossing(rule)).sort((a, b) => a.at - b.at);
            sorted.forEach((rule, i) => {
                const next = sorted[i + 1];
                if (next && next.at - rule.at > 0.1 && next.at - rule.at <= (rule.thickness + next.thickness) / 2 + 0.2) hiding.add(rule).add(next);
            });
        }
        return new Set(page.rules.filter(rule => {
            if (hiding.has(rule)) return false;
            const { x0, y0, x1, y1 } = ruleBox(rule);
            if (areas.has(rule.path) || rule.thickness > 3 || !boxesTouch({ x0, y0, x1, y1 }, own)) return false;
            return inTables.has(rule) || x0 < own.x0 || x1 > own.x1 || y0 < own.y0 || y1 > own.y1;
        }).map(rule => rule.path));
    }

    /**
     * The pictures and drawings of a page with text that are worth keeping, strips and strokes
     * joined into one. A drawing around or behind text (a rounded frame, a background) is left out:
     * the text is written on its own, and a picture of an empty frame would only push it aside.
     * A chart or a stamp is kept with the labels in it, which are taken out of the text.
     * @returns {{kept: Array<Object>, left: number, text: Array<string>, isDrawing: ?string}} kept:
     *   { box, dpi, rulings, whole }, see drawPicture; left: how many were left out; text: the labels
     *   that are in a picture; isDrawing: for a page that is one drawing, or text drawn as shapes, the
     *   note it is written as a picture with
     */
    picturesToKeep(page) {
        const result = { kept: [], left: 0, text: [], isDrawing: null };
        const pageArea = page.width * page.height;
        const letters = page.chars.filter(char => char.text !== ' ');
        const keep = (box, dpi, rulings) => result.kept.push({ box, dpi, rulings, whole: false });
        const keepWhole = box => {
            const labels = lettersInBox(page, box);
            result.kept.push({ box: intersectBoxes(box, { x0: 0, y0: 0, x1: page.width, y1: page.height }), dpi: 220, rulings: true, whole: true });
            if (labels.length > 0) result.text.push(textPieces(labels).map(piece => piece.chars.map(char => char.text).join('')).join(' '));
            const gone = new Set(labels);
            page.chars = page.chars.filter(char => !gone.has(char));
        };

        for (const box of mergeTouchingBoxes(page.images, 1)) {
            if (Math.min(boxWidth(box), boxHeight(box)) < MIN_PICTURE_SIDE) continue;
            const isBackground = boxArea(box) > pageArea * 0.4 && lettersInBox(page, box).length > MAX_SCAN_LETTERS &&
                !this.holdsWriting(page, box);
            if (isBackground || isBehindText(page, box)) result.left++;
            else keep(box, Math.min(PICTURE_MAX_DPI, Math.max(PICTURE_MIN_DPI, box.dpi)), false);
        }

        const codes = findCodes(page);
        const coded = new Set(codes.flatMap(code => code.parts.map(part => part.rule || part)));
        page.fills = page.fills.filter(fill => !coded.has(fill));
        page.rules = page.rules.filter(rule => !coded.has(rule));
        for (const code of codes) keep(growBox(code, 0.5), 220, true);

        for (const { box, isLabelled } of this.barCharts(page)) {
            if (isLabelled) keepWhole(growChart(page, box));
            else if (lettersInBox(page, box).length > 0) result.left++;
            else keep(box, 220, true);
        }

        // A drawing's own straight lines and rectangles stay within it. Any that go on past it are a
        // table's borders or an underline, which the document writes itself.
        const ownsRulings = box => {
            const own = growBox(box, 3);
            return [...page.fills, ...page.rules.map(ruleBox)].every(rule => !boxesTouch(rule, box) ||
                (rule.x0 >= own.x0 && rule.x1 <= own.x1 && rule.y0 >= own.y0 && rule.y1 <= own.y1));
        };
        const isInPicture = box => result.kept.some(({ box: picture }) => boxArea(intersectBoxes(picture, box)) > boxArea(box) * 0.8);
        // Frames around text are set aside, so what else is in them isn't taken for part of them
        const frames = page.drawings.filter(drawing => drawing.y1 - drawing.y0 > 12 && isFrame(drawing) && lettersInBox(page, drawing).length > 0);
        const loose = [...page.drawings.filter(drawing => !frames.includes(drawing) && !page.bars.has(drawing.order)), ...this.looseAreas(page, result)];
        const drawings = mergeTouchingBoxes(loose, 3).filter(box => Math.min(boxWidth(box), boxHeight(box)) >= MIN_PICTURE_SIDE &&
            Math.max(boxWidth(box), boxHeight(box)) >= 10 && !isInPicture(box) && !(isStrip(box) && box.parts.length > 8));
        result.left += frames.length;

        if (letters.length <= MAX_SCAN_LETTERS) {
            const sketch = this.sketchedTable(page, drawings);
            const area = Math.max(0, ...[...drawings, ...sketch].map(boxArea));
            if (area > pageArea * 0.5) return { ...result, isDrawing: 'pdfScannedPages' };
            if (drawings.length > MAX_SEPARATE_DRAWINGS) return { ...result, isDrawing: 'pdfUnreadableText' };
        }
        const tables = drawings.length > 0 ? this.tablesOf(page) : [];
        for (const box of joinDrawings(page, drawings)) {
            const inside = lettersInBox(page, box);
            const kind = inside.length > 0 && !box.parts[0].parts ? kindOfDrawing(page, box, inside) : 'ink';
            const chart = hasAxes(page, box, tables) ? growChart(page, box) : null;
            if (chart && areLabels(page, chart, lettersInBox(page, chart))) keepWhole(chart);
            else if (kind === 'behind') result.left++;
            else if (kind === 'figure') keepWhole(growBox(box, 1));
            else keep(box, 220, ownsRulings(box));
        }
        // A band across the page with a logo on it is kept as one picture, which shows the logo too
        result.kept = result.kept.filter(({ box }) => !result.kept.some(other => boxArea(other.box) > boxArea(box) * 1.1 &&
            boxArea(intersectBoxes(other.box, box)) > boxArea(box) * 0.95));
        return result;
    }

    /**
     * The filled areas of a page that no table, chart or highlight accounts for: parts of a logo or
     * an emblem. Bands across the page, and strips down it, are decoration.
     * @param {{left: number}} result - Counts those left out
     * @returns {Array<Object>}
     */
    looseAreas(page, result) {
        // One painted over a part of some letters can't be written with them
        const crossed = page.fills.filter(fill => !fill.isClear && brightness(fill.color) < DARK_FILL && !this.isBar(page, fill) &&
            lettersInBox(page, fill).some(char => char.order < fill.order && !char.isMark));
        result.left += crossed.length;
        const dark = [...page.fills.filter(fill => !fill.isClear && brightness(fill.color) < DARK_FILL), ...page.backdrops]
            .filter(area => lettersInBox(page, area).length === 0);
        if (dark.length === 0) return [];
        const tables = this.tablesOf(page);
        const loose = dark.filter(area => {
            const [width, height] = [boxWidth(area), boxHeight(area)];
            if (page.bars.has(area.order) || isCellShading(tables, area) || this.isBar(page, area)) return false;
            if (result.kept.some(({ box }) => boxArea(intersectBoxes(box, area)) > boxArea(area) * 0.8)) return false;
            const holdsPicture = result.kept.some(({ box }) => boxArea(intersectBoxes(box, area)) > boxArea(box) * 0.8);
            if (((width > page.width * 0.55 && height < 60) && !holdsPicture) || (height > 200 && width < 15) || width * height > page.width * page.height * 0.5) {
                if (width > 20 && height > 8) result.left++;
                return false;
            }
            return true;
        });
        // The blocks of one logo stand a little apart
        const logos = mergeTouchingBoxes(loose, 6).flatMap(box => (lettersInBox(page, box).length > 0 ? box.parts : [box]));
        return logos.filter(area => !isStrip(area)).map(area => ({ ...area, points: [], outline: [[area.x0, area.y0], [area.x1, area.y0], [area.x1, area.y1], [area.x0, area.y1]],
            curved: false, closed: true, fills: true, strokes: false, color: area.color || null }));
    }

    /**
     * Grids crossed by a drawing's slanted lines, with next to no text in their squares: a plan of
     * rooms or land, not a table
     */
    sketchedTable(page, drawings) {
        return this.tablesOf(page).filter(table => {
            const cells = (table.xs.length - 1) * (table.ys.length - 1);
            const own = drawings.filter(box => boxesTouch(box, table));
            const strokes = own.flatMap(box => box.parts).filter(part => part.strokes && !part.curved);
            return strokes.length >= 5 && rowsOf(lettersInBox(page, table)) <= cells * 0.3 &&
                sum(own.map(box => boxArea(intersectBoxes(box, table)))) > boxArea(table) * 0.15;
        });
    }

    /**
     * Charts drawn as plain rectangles, which would otherwise pass for shading: three bars or more
     * that stand on one line, or start from one, and differ in length
     * @returns {Array<{box: Object, isLabelled: boolean}>} Each one's box, with the axis lines that
     *   touch it, and whether what is written in it or on its bars is its labels
     */
    barCharts(page) {
        const bars = page.fills.filter(fill => Math.min(boxWidth(fill), boxHeight(fill)) >= 3 && lettersInBox(page, fill).length === 0);
        const charts = [];
        for (const [base, length] of [[bar => bar.y1, boxHeight], [bar => bar.x0, boxWidth]]) {
            for (const position of clusterPositions(bars.map(base), 1)) {
                const group = bars.filter(bar => Math.abs(base(bar) - position) <= 1);
                if (group.length < 3 || new Set(group.map(bar => Math.round(length(bar) / 2))).size < 3) continue;
                const box = group.reduce(unionBoxes);
                const isAxis = rule => boxesTouch(rule, chart, 3) &&
                    Math.max(boxWidth(rule), boxHeight(rule)) < Math.max(boxWidth(box), boxHeight(box)) * 2;
                let chart = box;
                // Twice: an axis can stand clear of the bars and touch only the other axis
                for (let pass = 0; pass < 2; pass++) chart = [chart, ...page.rules.map(ruleBox).filter(isAxis)].reduce(unionBoxes);
                if (Math.min(boxWidth(chart), boxHeight(chart)) < 10 || charts.some(other => boxesTouch(other.box, chart, 0))) continue;
                const letters = lettersInBox(page, chart);
                const isLabelled = letters.length > 0 && group.every(bar => brightness(bar.color) < DARK_FILL) && length === boxHeight &&
                    areLabels(page, chart, letters) && textPieces(letters).every(piece => piece.chars.length <= 12);
                // With room for half the width of the axes
                charts.push({ isLabelled, box: intersectBoxes({ x0: 0, y0: 0, x1: page.width, y1: page.height }, growBox(chart, 1)) });
            }
        }
        return charts;
    }

    /**
     * Find the dark areas that do nothing but black out text, by their order: page.bars. They are
     * written as blocks, so their outlines aren't a table's lines, nor they a drawing.
     */
    takeBars(page) {
        const covered = new Map();
        for (const { char, cover } of page.hidden) {
            if (cover.color === null || brightness(cover.color) > DARK_BAR || Math.abs(char.angle) > 2) continue;
            covered.set(cover, (covered.get(cover) || 0) + (char.x1 - char.x0) * char.size);
        }
        const bars = [...covered].filter(([cover, area]) => area > boxArea(cover) * 0.25).map(([cover]) => cover);
        page.bars = new Set(bars.map(({ order }) => order));
        // Outlined in the same step, or in the one right after
        const isOutline = rule => bars.some(bar => rule.order >= bar.order && rule.order <= bar.order + 6 && isWithin(ruleBox(rule), growBox(bar, 2)));
        if (bars.length > 0) page.rules = page.rules.filter(rule => !isOutline(rule));
    }

    /** Whether a dark area is a bar in a line of text, as names are blacked out: as high as the line */
    isBar(page, area) {
        if (area.color === null || area.color === undefined || brightness(area.color) > DARK_BAR) return false;
        const char = this.letterBeside(page, area);
        return Boolean(char) && area.y0 < char.y - char.size * 0.35 && area.y1 > char.y - char.size * 0.2 && boxHeight(area) > char.size * 0.5 && boxHeight(area) < char.size * 2 && boxWidth(area) > char.size * 0.8;
    }

    /** The letter nearest to an area among those on a line that runs through its middle */
    letterBeside(page, area) {
        const middle = (area.y0 + area.y1) / 2;
        let best = null;
        for (const char of page.chars) {
            if (char.text === ' ' || char.isMark || middle < char.y - char.size * 0.95 || middle > char.y + char.size * 0.25) continue;
            const distance = Math.max(0, char.x0 - area.x1, area.x0 - char.x1);
            if (!best || distance < best.distance) best = { char, distance };
        }
        return best && best.char;
    }

    /**
     * Write the bars that black out words as blocks as wide, and report the text that something
     * painted over it hides. That text itself is written nowhere.
     */
    placeBars(page) {
        const bars = [];
        const place = (area, color, { y, size, font }) => {
            const box = { x0: area.x0, x1: area.x1, y0: y - size, y1: y };
            // What was written on the bar afterwards shows in its place
            if (lettersInBox(page, box).length > 0 || bars.some(bar => Math.abs(bar.y - y) < size * 0.5 && bar.x0 < box.x1 && bar.x1 > box.x0)) return;
            // A block is about 0.7 of the letter size wide
            bars.push({
                text: '█'.repeat(Math.max(1, Math.round(boxWidth(box) / (size * 0.7)))), unread: false, x0: area.x0, x1: area.x1, y, size,
                angle: 0, show: -1, spaced: 0, order: Infinity, isMark: true, bold: false, italic: false, color, font
            });
        };
        const rows = new Map();
        for (const { char, cover } of page.hidden) {
            if (Math.abs(char.angle) > 2 || cover.color === null || brightness(cover.color) > DARK_BAR) continue;
            const key = `${cover.order} ${Math.round(char.y)}`;
            if (!rows.has(key)) rows.set(key, { cover, chars: [] });
            rows.get(key).chars.push(char);
        }
        for (const { cover, chars } of rows.values()) {
            const own = { x0: Math.min(...chars.map(char => char.x0)), x1: Math.max(...chars.map(char => char.x1)) };
            const isPlain = !cover.contains && cover.y1 - cover.y0 < chars[0].size * 2.5;
            place(isPlain ? cover : own, cover.color, chars[0]);
        }
        if (page.fills.length > 0) {
            const tables = this.tablesOf(page);
            for (const fill of page.fills) {
                if (fill.isClear || !this.isBar(page, fill) || lettersInBox(page, fill).length > 0 || isCellShading(tables, fill) ||
                    page.pictures.some(picture => boxArea(intersectBoxes(picture, fill)) > boxArea(fill) * 0.5)) continue;
                place(fill, fill.color, this.letterBeside(page, fill));
            }
        }
        page.chars.push(...bars);
        // Once a page: how much is hidden is no one's business either
        if (page.hidden.length > 0) this.addFinding('pdfCoveredText', '', page.number);
        page.hidden = [];
    }

    /** Put pictures no higher than a line of text into the line they stand on: an icon, a bullet */
    placeSmallPictures(page) {
        page.pictures = page.pictures.filter(picture => {
            const beside = this.letterBeside(page, picture);
            if (!beside || boxHeight(picture) > beside.size * 1.7 || boxWidth(picture) > beside.size * 12) return true;
            page.chars.push({
                text: '\uFFFC', picture, unread: false, x0: picture.x0, x1: picture.x1, y: beside.y, size: beside.size, angle: 0, show: -1, spaced: 0,
                order: Infinity, isMark: true, bold: false, italic: false, color: null, font: beside.font
            });
            return false;
        });
    }

    // ---- The document --------------------------------------------------------------------------

    /**
     * @param {Array<Object>} pages - See readPage
     * @param {boolean} signed - Whether the PDF is digitally signed
     * @returns {Object} The parsed document
     */
    buildDocument(pages, signed) {
        this.addFinding('pdfLayout');
        if (signed) this.addFinding('pdfSignature');
        this.fixTurkishLetters(pages);

        const written = pages.filter(page => !page.picture && !page.lost);
        for (const page of written) {
            this.keepLightText(page);
            page.lines = this.buildLines(page.chars);
        }
        const { header, footer } = this.takeHeadersAndFooters(written);
        this.measureText(written);

        const elements = [];
        const notes = [];
        for (const page of pages) this.appendPage(elements, notes, page);
        this.appendNotes(elements, notes);

        this.reportFonts(written);
        const pageSetup = this.pageSetup(pages, header, footer);
        const finish = list => list.map(element => this.finishElement(element, pageSetup));
        const document = {
            elements: finish(elements),
            header: header.length > 0 ? finish(header) : null,
            footer: footer.length > 0 ? finish(footer) : null,
            pageSetup,
            findings: []
        };
        document.findings = PDF_FINDING_CODES.filter(code => this.findings.has(code)).map(code => this.findings.get(code));
        return document;
    }

    /**
     * Put back the Turkish letters of fonts that give them as Ý, Þ or ð. Those are Icelandic letters
     * too, so a font is fixed only when it has none of the six letters written rightly (a font with
     * both means what it says) and the document reads as Turkish; and never a word with an accent
     * Turkish doesn't use, such as Þórður.
     */
    fixTurkishLetters(pages) {
        const isMisread = text => Object.prototype.hasOwnProperty.call(MISREAD_TURKISH, text);
        const right = new Set(Object.values(MISREAD_TURKISH));
        const written = pages.filter(page => !page.picture);
        const rightFonts = new Set(pages.flatMap(page => page.chars.filter(char => right.has(char.text)).map(char => char.font.id)));
        const words = written.flatMap(page => this.drawnWords(page.chars));
        const fixedText = word => word.map(({ text }) => (isMisread(text) ? MISREAD_TURKISH[text] : text)).join('');

        const known = words.map(word => fixedText(word).toLocaleLowerCase('tr').replace(/[^\p{L}]/gu, '')).filter(text => TURKISH_WORDS.has(text));
        if (known.length < 2 && !known.some(text => text.length > 4)) return;
        for (const word of words) {
            if (word.some(({ text }) => FOREIGN_LETTER.test(text))) continue;
            for (const char of word) {
                if (!isMisread(char.text) || rightFonts.has(char.font.id)) continue;
                const fixed = MISREAD_TURKISH[char.text];
                this.addFinding('pdfTurkishLetters', `${char.text} → ${fixed}`);
                char.text = fixed;
            }
        }
    }

    /** Letters as words, in the order they were drawn, before there are lines to go by */
    drawnWords(chars) {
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

    // ---- Lines ---------------------------------------------------------------------------------

    /**
     * Gather letters into lines, top to bottom, each a list of words
     * @param {Array<Object>} chars - Letters (see PdfPageInterpreter)
     * @returns {Array<Object>} Lines: { words, x0, x1, y, size, text }
     */
    buildLines(chars) {
        const rows = [];
        // Larger letters first, so a line's own letters set its baseline before superscripts join it
        const letters = chars.filter(char => char.size > 1).sort((a, b) => a.y - b.y || a.x0 - b.x0);
        for (const char of letters) {
            let row = null;
            for (let i = rows.length - 1; i >= 0 && i >= rows.length - 6; i--) {
                const top = Math.max(char.y - char.size * 0.75, rows[i].y - rows[i].size * 0.75);
                const bottom = Math.min(char.y + char.size * 0.2, rows[i].y + rows[i].size * 0.2);
                if (bottom - top > Math.min(char.size, rows[i].size) * 0.5) {
                    row = rows[i];
                    break;
                }
            }
            if (!row) {
                rows.push({ y: char.y, size: char.size, chars: [char] });
                continue;
            }
            row.chars.push(char);
            if (char.text !== ' ' && char.size > row.size * 1.1) {
                row.size = char.size;
                row.y = char.y;
            }
        }
        return rows.map(row => this.buildLine(row.chars)).filter(Boolean).sort((a, b) => a.y - b.y || a.x0 - b.x0);
    }

    /**
     * One line of letters as words, with the gap before each
     * @returns {?Object} null for a line of spaces
     */
    buildLine(chars) {
        const sorted = chars.filter(char => char.text !== ' ').sort((a, b) => a.x0 - b.x0);
        if (sorted.length === 0) return null;
        const spaces = chars.filter(char => char.text === ' ').sort((a, b) => a.x0 - b.x0);
        const size = heaviestGroup(sorted.map(char => [char.size, char.x1 - char.x0]), 0.3).value;
        const y = heaviestGroup(sorted.filter(char => char.size > size * 0.9).map(char => [char.y, char.x1 - char.x0]), 0.5).value;

        // Letters drawn twice, a hair apart, are one bold letter
        const letters = [];
        for (const char of sorted) {
            const twin = letters.slice(-3).find(other => other.text === char.text && Math.abs(other.x0 - char.x0) < size * 0.12 &&
                Math.abs(other.y - char.y) < size * 0.12);
            if (twin) twin.bold = true;
            else letters.push(char);
        }

        const gaps = letters.slice(1).map((char, i) => char.x0 - letters[i].x1 - letters[i].spaced);
        // Letters set apart by their positions ("D İ L E K Ç E"): most gaps are as wide as a space
        const usual = spaces.length === 0 && gaps.length > 3 ? median(gaps) : 0;
        const threshold = usual > size * 0.12 ? usual * 1.6 : size * 0.18;

        const words = [];
        let spaceAt = 0;
        letters.forEach((char, i) => {
            const previous = letters[i - 1];
            let spaced = false;
            while (spaceAt < spaces.length && spaces[spaceAt].x0 < char.x0 - 0.01) {
                if (previous && spaces[spaceAt].x0 >= previous.x0) spaced = true;
                spaceAt++;
            }
            if (!previous || spaced || gaps[i - 1] > threshold || (char.isMark || previous.isMark) && gaps[i - 1] > size * 0.05) {
                words.push({ x0: char.x0, x1: char.x1, gap: previous ? char.x0 - previous.x1 : 0, chars: [char], tab: false });
            } else {
                const word = words[words.length - 1];
                word.chars.push(char);
                word.x1 = Math.max(word.x1, char.x1);
            }
        });
        for (const word of words) word.text = word.chars.map(char => char.text).join('');
        return this.lineOf(words, y, size);
    }

    lineOf(words, y, size) {
        return { words, x0: words[0].x0, x1: Math.max(...words.map(word => word.x1)), y, size, text: words.map(word => word.text).join(' ') };
    }

    // ---- Headers and footers -------------------------------------------------------------------

    /**
     * Take the lines repeated at the top and bottom of the pages, and the page numbers, out of the
     * pages. The rest of a page is its body.
     * @param {Array<Object>} pages - The pages with text
     * @returns {{header: Array<Object>, footer: Array<Object>}} The repeated lines as paragraphs
     */
    takeHeadersAndFooters(pages) {
        const result = { header: [], footer: [] };
        const pattern = line => line.text.replace(/\d+/g, '#').replace(/\s+/g, '');
        // A page number is the page's own, or that plus the same offset on every page
        const numberOf = line => {
            const match = PAGE_NUMBER.exec(line.text);
            return match ? Number(match[1]) : null;
        };

        for (const edge of ['header', 'footer']) {
            const taken = [];
            // From the edge inwards, line by line, while the lines keep repeating
            for (let depth = 0; depth < 6; depth++) {
                const candidates = pages.map(page => {
                    const line = edge === 'header' ? page.lines[0] : page.lines[page.lines.length - 1];
                    // A table's own headings and totals are its cells' text, however often they repeat
                    const inZone = line && !this.isInTable(page, line) && (edge === 'header' ? line.y < page.height * 0.2 : line.y > page.height * 0.8);
                    return inZone ? { page, line } : null;
                }).filter(Boolean);

                const drop = ({ page, line }) => page.lines.splice(page.lines.indexOf(line), 1);
                const numbered = candidates.filter(({ line }) => numberOf(line) !== null);
                const offsets = heaviestGroup(numbered.map(({ page, line }) => [numberOf(line) - page.number, 1]), 0);
                const numbers = numbered.filter(({ page, line }) => numberOf(line) - page.number === offsets.value);
                // On a single page only "1" at the very edge, away from the text, is one
                const isNumbering = numbers.length > 1 || (numbers.length === 1 && offsets.value === 0 &&
                    this.standsApart(numbers[0].page, numbers[0].line, edge));
                if (isNumbering) {
                    for (const entry of numbers) {
                        this.addFinding('pdfPageNumbers', entry.line.text, entry.page.number);
                        drop(entry);
                    }
                    continue;
                }

                const groups = new Map();
                for (const entry of candidates) {
                    const key = pattern(entry.line);
                    const group = [...groups.values()].find(other => other.key === key && Math.abs(other.y - entry.line.y) <= 4);
                    if (group) group.entries.push(entry);
                    else groups.set(`${key} ${entry.line.y}`, { key, y: entry.line.y, entries: [entry] });
                }
                const repeated = [...groups.values()].sort((a, b) => b.entries.length - a.entries.length)[0];
                if (!repeated || repeated.entries.length < 2 || repeated.entries.length < pages.length * 0.6) break;
                // A line that differs only in its numbers holds the page number among other text
                const texts = new Set(repeated.entries.map(({ line }) => line.text));
                const line = repeated.entries[repeated.entries.length - 1].line;
                if (texts.size > 1) {
                    // Amounts, dates or annex numbers that differ are the pages' own text
                    if (!this.countsPages(repeated.entries, edge)) break;
                    const changing = this.changingWords(repeated.entries.map(entry => entry.line));
                    for (const entry of repeated.entries) this.addFinding('pdfPageNumbers', entry.line.text, entry.page.number);
                    const words = line.words.filter((word, i) => !changing.has(i));
                    if (words.length > 0) taken.push(this.lineOf(words, line.y, line.size));
                } else {
                    taken.push(line);
                }
                for (const entry of repeated.entries) drop(entry);
            }
            if (taken.length === 0) continue;

            taken.sort((a, b) => a.y - b.y);
            for (const line of taken) this.addFinding('pdfHeadersFooters', line.text);
            const page = pages[0];
            // Placed by the text area of the pages it heads
            this.measureText(pages);
            const area = { ...page.area, justified: false };
            this.markTabs(taken, area);
            for (const line of taken) result[edge].push(this.paragraphOf([line], area, page));
            result[`${edge}Lines`] = taken;
        }
        // The same picture at the same place on most pages (a letterhead) belongs to them all. Different
        // ones there, such as each page's signature, are the pages' own.
        for (const edge of ['header', 'footer']) {
            for (const picture of pages.length > 1 ? pages[pages.length - 1].pictures : []) {
                const inZone = edge === 'header' ? picture.y1 < pages[0].height * 0.25 : picture.y0 > pages[0].height * 0.8;
                const same = pages.map(page => page.pictures.find(other => isSamePicture(other, picture) && Math.abs(other.x0 - picture.x0) <= SAME_POSITION &&
                    Math.abs(other.y0 - picture.y0) <= SAME_POSITION && Math.abs(boxWidth(other) - boxWidth(picture)) <= SAME_POSITION));
                if (!inZone || same.filter(Boolean).length < Math.max(2, pages.length * 0.6)) continue;
                pages.forEach((page, i) => {
                    if (same[i]) page.pictures = page.pictures.filter(other => other !== same[i]);
                });
                const width = pages[0].width;
                const paragraph = this.pictureParagraph([picture], { left: DEFAULT_PDF_MARGIN, right: width - DEFAULT_PDF_MARGIN });
                result[edge][edge === 'header' ? 'unshift' : 'push'](paragraph);
                this.addFinding('pdfHeadersFooters');
            }
        }
        return result;
    }

    /** Whether a line at the edge of a page is well clear of the text next to it */
    standsApart(page, line, edge) {
        const next = edge === 'header' ? page.lines[1] : page.lines[page.lines.length - 2];
        const nearEdge = edge === 'header' ? line.y < page.height * 0.08 : line.y > page.height * 0.9;
        return nearEdge && (!next || Math.abs(next.y - line.y) > line.size * 2);
    }

    /**
     * Whether the numbers that change in a repeated line are page numbers: they go up with the pages,
     * and the line says so ("Sayfa 2", "2 / 5") or stands in the margin, clear of the text
     */
    countsPages(entries, edge) {
        const numbers = entries.map(({ line }) => (line.text.match(/\d+/g) || []).map(Number));
        const offsets = (at, from) => new Set(numbers.map((own, i) => own[at] - (from ? entries[i].page.number : 0)));
        const changing = numbers[0].map((number, at) => at).filter(at => offsets(at, false).size > 1);
        if (changing.length === 0 || changing.some(at => offsets(at, true).size > 1)) return false;
        return entries.every(({ page, line }) => /(?:^|\s)(?:sayfa|syf|page|s\.)\s*(?:no)?\s*[.:]?\s*\d/i.test(line.text) ||
            /(?:^|\s)\d{1,4}\s*\/\s*\d{1,4}\s*$/.test(line.text) || this.standsApart(page, line, edge));
    }

    /** The words of a repeated line that change from page to page: the page number, and what counts it */
    changingWords(lines) {
        const changing = new Set();
        lines[lines.length - 1].words.forEach((word, i) => {
            if (lines.some(line => !line.words[i] || line.words[i].text !== word.text)) changing.add(i);
        });
        const words = lines[lines.length - 1].words.map(word => word.text);
        // "Sayfa 2 / 5": the word before the number, and the count after it, go with it
        for (const i of [...changing]) {
            if (/^(?:sayfa|page|syf\.?|s\.)$/i.test(words[i - 1] || '')) changing.add(i - 1);
            if (/^(?:\/|of|-|\|)$/i.test(words[i + 1] || '') && /^\d+$/.test(words[i + 2] || '')) {
                changing.add(i + 1);
                changing.add(i + 2);
            }
        }
        return changing;
    }

    // ---- Measuring -----------------------------------------------------------------------------

    /** The page's tables, found once: see findTables */
    tablesOf(page) {
        if (!page.tables) page.tables = this.findTables(page);
        return page.tables;
    }

    /** Whether a line is level with one of the page's tables */
    isInTable(page, line) {
        return this.tablesOf(page).some(table => line.y > table.y0 && line.y - line.size / 2 < table.y1);
    }

    /**
     * Measure the text area the pages share: the margins, the usual font size and line pitch.
     * Pages of another width are measured on their own.
     */
    measureText(pages) {
        const groups = new Map();
        for (const page of pages) {
            const key = `${Math.round(page.width / 5)} ${Math.round(page.height / 5)}`;
            if (!groups.has(key)) groups.set(key, []);
            groups.get(key).push(page);
        }
        for (const group of groups.values()) {
            // The text in tables has the cells' margins, not the page's: it counts only when there is no other
            const outside = group.flatMap(page => page.lines.filter(line => !this.isInTable(page, line)));
            const all = group.flatMap(page => page.lines);
            const lines = outside.length > 0 ? outside : all;
            const { width } = group[0];
            const long = lines.filter(line => line.x1 - line.x0 > width * 0.4);
            const size = heaviestGroup(lines.map(line => [line.size, line.x1 - line.x0]), 0.3).value || DEFAULT_PDF_FONT_SIZE;

            // The left margin is where most lines start, unless some, hanging out of it, start before
            const starts = heaviestGroup(lines.map(line => [line.x0, 1]), SAME_POSITION);
            let left = starts.weight > 0 ? starts.value : DEFAULT_PDF_MARGIN;
            for (const line of long) {
                if (line.x0 < left - SAME_POSITION && lines.filter(other => Math.abs(other.x0 - line.x0) <= SAME_POSITION).length >
                    Math.max(1, lines.length * 0.05)) left = line.x0;
            }
            if (left > width * 0.4) left = Math.min(...lines.map(line => line.x0));
            // The right margin is where justified lines end, else the furthest any line reaches
            const ends = heaviestGroup(long.map(line => [line.x1, 1]), 1.5);
            const furthest = Math.max(left + 1, ...long.map(line => line.x1));
            const justified = ends.weight >= Math.max(3, long.length * 0.25);
            let right = justified && lines.filter(line => line.x1 > ends.value + 3).length <= lines.length * 0.05 ? ends.value : furthest;
            // Too few long lines to tell: a page with equal margins
            if (!justified && (long.length < 4 || right < width * 0.6)) right = Math.max(right, width - left);
            const pitch = {};
            for (const page of group) {
                for (let i = 1; i < page.lines.length; i++) {
                    const [above, below] = [page.lines[i - 1], page.lines[i]];
                    if (Math.abs(above.size - below.size) > 0.6) continue;
                    const key = Math.round(below.size);
                    (pitch[key] ||= []).push([below.y - above.y, 1]);
                }
            }
            const pitchOf = lineSize => {
                const entries = (pitch[Math.round(lineSize)] || []).filter(([value]) => value > lineSize * 0.9 && value < lineSize * 2.6);
                const usual = heaviestGroup(entries, 0.6);
                return usual.weight >= 2 || entries.length === 1 ? usual.value : lineSize * SINGLE_LINE;
            };
            const top = Math.min(...all.map(line => line.y - line.size), group[0].height);
            const bottom = Math.max(...all.map(line => line.y + line.size * 0.25), 0);
            // Lines of uneven length don't show the right margin well; the middle of the page does as well
            const middle = !justified && Math.abs((left + right - width) / 2) < 12 ? width / 2 : null;
            const area = { left, right, middle, size, justified, pitchOf, top, bottom, ...this.reachOfPictures(group, { left, right, top, bottom }) };
            for (const page of group) page.area = area;
        }
    }

    /**
     * How far up and down the pictures of a short document go past its text: its margins have to
     * leave room for them, or a picture that shares a page with text moves to the next. In a longer one
     * every other page would pay for it. Without any text the pictures alone say where the margins are.
     * @returns {Object} pageTop and pageBottom, and left and right where there is no text
     */
    reachOfPictures(pages, { left, right, top, bottom }) {
        const pictures = pages.length <= 2 ? pages.flatMap(page => page.pictures || []) : [];
        if (pictures.length === 0) return { pageTop: top, pageBottom: bottom };
        const { width, height } = pages[0];
        const { x0, y0, x1, y1 } = pictures.reduce(unionBoxes);
        const reach = {
            pageTop: Math.max(MIN_PDF_MARGIN, Math.min(top, y0)),
            // The line a picture stands on is a little higher than the picture
            pageBottom: Math.min(height - MIN_PDF_MARGIN, Math.max(bottom, y1 + 12))
        };
        if (pages.some(page => page.lines.length > 0)) return reach;
        return { ...reach, left: Math.max(MIN_PDF_MARGIN, Math.min(left, x0)), right: Math.min(width - MIN_PDF_MARGIN, Math.max(right, x1)) };
    }

    /**
     * The page setup written: UDF has only A4, so another size keeps its text width where it fits
     * @returns {Object} See DocxParser.parsePageSetup
     */
    pageSetup(pages, header, footer) {
        const landscape = pages.filter(page => page.width > page.height).length > pages.length / 2;
        const main = pages.filter(page => (page.width > page.height) === landscape);
        const [width, height] = landscape ? [A4_POINTS[1], A4_POINTS[0]] : A4_POINTS;
        for (const page of pages) {
            const isA4 = Math.abs(page.width - width) <= 6 && Math.abs(page.height - height) <= 6;
            if (!isA4) this.addFinding('pdfPageSetup', `${Math.round(page.width * 25.4 / 72)} × ${Math.round(page.height * 25.4 / 72)} mm`, page.number);
        }

        const measured = main.filter(page => page.area);
        const margin = value => Math.round(Math.max(MIN_PDF_MARGIN, value) * 10) / 10;
        if (measured.length === 0) {
            // Pictures of pages only: as large as the paper lets them be
            return { leftMargin: MIN_PDF_MARGIN, rightMargin: MIN_PDF_MARGIN, topMargin: MIN_PDF_MARGIN, bottomMargin: MIN_PDF_MARGIN, landscape };
        }
        const { area } = measured[0];
        const leftMargin = margin(Math.min(area.left, width * 0.4));
        const setup = {
            leftMargin,
            rightMargin: margin(width - leftMargin - (area.right - area.left)),
            topMargin: margin(Math.min(MAX_PDF_VERTICAL_MARGIN, area.pageTop)),
            bottomMargin: margin(Math.min(measured.length > 1 ? MAX_PDF_VERTICAL_MARGIN : DEFAULT_PDF_MARGIN, height - area.pageBottom)),
            landscape
        };
        if (header.length > 0) setup.headerOffset = margin(Math.min(setup.topMargin / 2, 35.4));
        if (footer.length > 0) setup.footerOffset = margin(Math.min(setup.bottomMargin / 2, 35.4));
        return setup;
    }

    // ---- Pages ---------------------------------------------------------------------------------

    /**
     * Add a page's content to the document, joining the paragraph and the table that run on from
     * the page before, and keeping a page break only where that page ended early
     */
    appendPage(elements, notes, page) {
        if (page.lost) return;
        const previous = this.lastPage;
        const isFirst = elements.length === 0;
        if (isFirst) this.lastPage = null;
        if (page.picture) {
            if (!isFirst) elements.push({ type: 'pageBreak' });
            elements.push({ type: 'pagePicture', page });
            this.lastPage = { page, full: true, picture: true };
            return;
        }

        const { blocks, notes: pageNotes } = this.pageBlocks(page);
        notes.push(...pageNotes);
        if (blocks.length === 0) return; // An empty sheet
        const { area } = page;
        const last = elements[elements.length - 1];
        const first = blocks[0];

        // What was left of the page before (a page that ends early says nothing of the bottom margin:
        // the least it can have is the most written)
        const foot = page => page.textBottom || Math.max(page.area.bottom, page.height - MAX_PDF_VERTICAL_MARGIN);
        const room = previous && !previous.picture ? foot(previous.page) - previous.bottom : 0;
        const littleRoom = Math.max(page.height * 0.12, area.pitchOf(area.size) * 5);

        let joined = false;
        if (!isFirst && previous && !previous.picture) {
            // Text and tables go on only from the foot of a page to the top of the next. A table also
            // stops where its next row didn't fit.
            const nextRow = first.type === 'table' ? (first.bottom - first.top) / first.rows.length * 1.5 : 0;
            const startsAtTop = first.top - area.top <= littleRoom;
            const runsOn = startsAtTop && room <= Math.max(littleRoom, nextRow);
            if (last.type === 'table' && first.type === 'table' && runsOn && this.sameColumns(last, first)) {
                this.joinTables(last, first);
                blocks.shift();
                joined = true;
            } else if (last.type === 'paragraph' && first.type === 'paragraph' && last.lines && first.lines &&
                previous.page.area === area && startsAtTop && room <= littleRoom && this.continues(last.lines, first.lines[0], area, true)) {
                blocks[0] = this.paragraphOf([...last.lines, ...first.lines], area, page);
                blocks[0].spaceBefore = last.spaceBefore;
                elements.pop();
                joined = true;
            }
        }
        if (!isFirst && !joined) {
            // Whether what this page starts with would have fitted on the one before
            const needed = first.type === 'paragraph' && first.lines
                ? first.lines.length * area.pitchOf(area.size)
                : first.bottom - first.top;
            const wasShort = room > littleRoom && room > needed + area.size;
            if (!previous || previous.picture || wasShort || previous.page.area !== area) elements.push({ type: 'pageBreak' });
        }

        area.tight = this.missingHeight(blocks, page);
        let above = joined ? blocks[0] || null : null;
        blocks.forEach((block, i) => {
            if (!(joined && i === 0 && block === above)) this.appendSpace(elements, above, block, area, i === 0);
            elements.push(block);
            above = block;
        });
        const lastBlock = blocks[blocks.length - 1] || last;
        this.lastPage = { page, bottom: Math.max(lastBlock.bottom || 0, ...blocks.map(block => block.bottom)), picture: false };
    }

    /**
     * How much of a page's empty space has to go for all of it to fit the page written: pictures
     * that reach the paper's edges stand on lines a little higher than they are
     */
    missingHeight(blocks, page) {
        const pictures = blocks.filter(block => (block.runs || []).some(run => run.type === 'image')).length;
        const { area } = page;
        if (pictures === 0 || area.pageBottom === undefined || area.pageBottom <= area.bottom) return 0;
        const [bottom, top] = [Math.max(...blocks.map(block => block.bottom)), Math.max(MIN_PDF_MARGIN, area.pageTop)];
        return Math.max(0, bottom - blocks[0].top + pictures * 8 - (page.height - MIN_PDF_MARGIN - top) + Math.max(0, blocks[0].top - top));
    }

    /**
     * Keep the empty space above a block: as empty lines where whole lines fit it, as petitions
     * are typed, else as space above the paragraph
     */
    appendSpace(elements, above, block, area, isPageTop) {
        if (isPageTop && elements.length > 0 && elements[elements.length - 1].type !== 'pageBreak') return;
        const firstSize = block.lines ? block.lines[0].size : area.size;
        const pitch = area.pitchOf(firstSize);
        // From where the text above ends to where this starts, less an ordinary line's own space
        const gap = above ? block.top - above.bottom : block.top - area.pageTop;
        const usual = above && above.lines && block.lines ? pitch - firstSize * 1.25 : 0;
        let extra = gap - Math.max(0, usual);
        if (area.tight > 0 && extra > 0) {
            const less = Math.min(extra, area.tight);
            [extra, area.tight] = [extra - less, area.tight - less];
        }
        if (extra < 2) return;
        const lines = Math.round(extra / pitch);
        if (lines >= 1 && lines <= MAX_EMPTY_LINES && Math.abs(extra - lines * pitch) <= pitch * 0.2 * Math.sqrt(lines)) {
            const spacing = Math.max(1, Math.round(pitch / (firstSize * SINGLE_LINE) * 20) / 20);
            for (let i = 0; i < lines; i++) {
                elements.push({ type: 'paragraph', runs: [], alignment: 'left', lineSpacing: spacing, markRun: { fontFamily: this.familyOf(block), fontSize: halfPoint(firstSize) } });
            }
        } else if (block.type === 'paragraph') {
            block.spaceBefore = halfPoint(extra);
        }
    }

    familyOf(block) {
        const run = (block.runs || []).find(item => item.type === 'text');
        return run ? run.fontFamily : 'Times New Roman';
    }

    /**
     * A page's paragraphs, tables and pictures, top to bottom
     * @returns {{blocks: Array<Object>, notes: Array<Object>}} notes: the footnotes at its foot
     */
    pageBlocks(page) {
        const { area } = page;
        const tables = this.tablesOf(page);
        const inTables = new Set();
        for (const table of tables) {
            const box = { x0: table.x0 - 1, y0: table.y0 - 1, x1: table.x1 + 1, y1: table.y1 + 1 };
            for (const line of page.lines) {
                for (const word of line.words) {
                    const [x, y] = [(word.x0 + word.x1) / 2, line.y - line.size / 3];
                    if (x > box.x0 && x < box.x1 && y > box.y0 && y < box.y1) inTables.add(word);
                }
            }
        }
        this.styleWords(page, tables);

        let lines = page.lines;
        if (inTables.size > 0) {
            lines = lines.map(line => {
                const words = line.words.filter(word => !inTables.has(word));
                return words.length === line.words.length ? line : (words.length > 0 ? this.lineOf(words, line.y, line.size) : null);
            }).filter(Boolean);
        }
        const footnotes = this.takeFootnotes(page, lines);
        lines = lines.filter(line => !footnotes.includes(line));

        const blocks = [];
        for (const table of tables) {
            const content = page.lines.flatMap(line => {
                const words = line.words.filter(word => inTables.has(word));
                return words.map(word => ({ word, y: line.y, size: line.size }));
            });
            blocks.push(this.tableOf(table, content, page));
        }
        // Text between two tables stands on its own, and so do columns side by side
        const edges = tables.map(table => (table.y0 + table.y1) / 2).sort((a, b) => a - b);
        const groups = new Map();
        for (const line of lines) {
            const group = edges.filter(y => y < line.y).length;
            if (!groups.has(group)) groups.set(group, []);
            groups.get(group).push(line);
        }
        for (const group of groups.values()) {
            for (const region of this.splitColumns(group, area, page)) {
                this.markTabs(region.lines, region.area);
                blocks.push(...this.paragraphs(region.lines, region.area, page, region.order));
            }
        }
        // Columns are read one after the other, so their blocks keep the order they were found in
        const position = block => (block.order === undefined ? block.top : block.order);
        blocks.sort((a, b) => position(a) - position(b));

        for (const group of this.levelPictures(page.pictures)) {
            const picture = group.reduce(unionBoxes);
            const table = tables.find(({ x0, y0, x1, y1 }) => boxArea(intersectBoxes(picture, { x0, y0, x1, y1 })) > boxArea(picture) * 0.7);
            const paragraph = this.pictureParagraph(group, area);
            if (table) {
                const cell = this.cellAt(blocks.find(block => block.source === table), picture);
                if (cell) {
                    cell.paragraphs = cell.paragraphs.filter(other => other.runs.length > 0);
                    cell.paragraphs.push({ ...paragraph, alignment: 'left', leftIndent: 0, rightIndent: 0 });
                    continue;
                }
            }
            if (lines.some(line => line.y > picture.y0 + 2 && line.y - line.size * 0.7 < picture.y1 - 2)) {
                this.addFinding('pdfPicturePlacement', '', page.number);
            }
            // After what starts above its middle
            const middle = (picture.y0 + picture.y1) / 2;
            let at = blocks.findIndex(block => block.top > Math.min(middle, picture.y0 + 12));
            if (at < 0) at = blocks.length;
            blocks.splice(at, 0, paragraph);
        }
        return {
            blocks,
            notes: footnotes.length > 0 ? this.paragraphs(footnotes, area, page).map(block => ({ ...block, page: page.number })) : []
        };
    }

    /**
     * The lines of a page's footnotes: smaller text under a short line at the left margin, at the
     * foot of the page
     */
    takeFootnotes(page, lines) {
        const { left, right, size } = page.area;
        const separator = page.rules.filter(rule => rule.horizontal && !rule.used && Math.abs(rule.from - left) <= 4 &&
            rule.to - rule.from > 30 && rule.to - rule.from < (right - left) * 0.55 && rule.at > page.height * 0.4)
            .sort((a, b) => b.at - a.at)[0];
        if (!separator) return [];
        const below = lines.filter(line => line.y > separator.at);
        if (below.length === 0 || below.some(line => line.size > size - 0.7)) return [];
        page.textBottom = separator.at;
        for (const line of below) {
            if (/^\d{1,3}\b|^[*†‡]/.test(line.text)) this.addFinding('pdfFootnotes', line.text, page.number);
        }
        if (!this.findings.has('pdfFootnotes')) this.addFinding('pdfFootnotes', below[0].text, page.number);
        return below;
    }

    /** The footnotes of every page, after the text, under a line of their own */
    appendNotes(elements, notes) {
        if (notes.length === 0) return;
        const text = value => ({ type: 'text', text: value, fontFamily: 'Times New Roman', fontSize: 10 });
        elements.push({ type: 'paragraph', runs: [], alignment: 'left' });
        elements.push({ type: 'paragraph', runs: [text('────────────────────')], alignment: 'left' });
        elements.push(...notes.map(note => ({ ...note, spaceBefore: 0 })));
    }

    /**
     * Keep white and other light text readable without the dark area it stands on: give it the area's
     * color as its background or, on a picture, drawing or gradient, make it black
     */
    keepLightText(page) {
        for (const char of page.chars) {
            if (!char.color || brightness(char.color) < 200) continue;
            const [x, y] = [(char.x0 + char.x1) / 2, char.y - char.size / 3];
            const isBehind = box => isInBox(box, x, y) && (box.isClear || box.order < char.order);
            const fill = page.fills.filter(box => isBehind(box) && brightness(char.color) - brightness(box.color) > 50).pop();
            if (fill) char.background = fill.color;
            else if ([page.images, page.drawings, page.backdrops].some(boxes => boxes.some(isBehind))) char.color = null;
        }
    }

    // ---- Underlines, strikethrough and highlighting --------------------------------------------

    /** Give each word the lines and fills drawn along it, which aren't part of a table */
    styleWords(page, tables) {
        const inTable = rule => tables.some(table => table.rules.has(rule));
        const rules = page.rules.filter(rule => rule.horizontal && rule.thickness <= 2.5 && !inTable(rule));
        for (const line of page.lines) {
            const near = rules.filter(rule => rule.at > line.y - line.size && rule.at < line.y + line.size * 0.45);
            const fills = page.fills.filter(fill => fill.y0 < line.y - line.size * 0.4 && fill.y1 > line.y - line.size * 0.2 &&
                boxHeight(fill) < line.size * 2.2 && !tables.some(table => boxesTouch(table, fill, -1)));
            if (near.length === 0 && fills.length === 0) continue;
            for (const word of line.words) {
                for (const char of word.chars) {
                    const middle = (char.x0 + char.x1) / 2;
                    for (const rule of near) {
                        if (middle < rule.from - 0.5 || middle > rule.to + 0.5) continue;
                        // A line much longer than the text, the width of the page, is a separator
                        const height = (char.y - rule.at) / char.size;
                        if (height > 0.15 && height < 0.5) char.strike = true;
                        else if (height <= 0.05 && height > -0.45 && rule.to - rule.from < (line.x1 - line.x0) + char.size * 4) char.underline = true;
                        else continue;
                        rule.used = true;
                    }
                    const fill = fills.find(box => middle > box.x0 && middle < box.x1 && (box.isClear || box.order < char.order) && !char.isMark);
                    if (fill) char.background = fill.color;
                }
            }
        }
    }

    // ---- Columns -------------------------------------------------------------------------------

    /**
     * Split lines set in two or more columns, so each column is read to its end. Text is in columns
     * where an empty strip runs down the page with prose on both sides of it: lines that fill their
     * side. Labels and values side by side, and signatures, don't fill theirs, and stay lines.
     * @returns {Array<{lines: Array<Object>, area: Object, order: number|undefined}>}
     */
    splitColumns(lines, area, page, depth = 0) {
        const whole = [{ lines, area }];
        if (lines.length < 6 || depth > 2) return whole;
        const line0 = lines[0];
        let best = null;
        for (let x = area.left + (area.right - area.left) * 0.2; x < area.right - (area.right - area.left) * 0.2; x += 2) {
            // The longest run of lines the strip isn't crossed in, and with text on both sides. The two
            // sides' lines needn't be level: columns can be set a few points apart
            let run = [];
            const consider = () => {
                const starts = [line => line.x0 < x, line => line.x1 > x].map(isOn => run.filter(isOn));
                const [from, to] = [Math.max(...starts.map(half => (half[0] || line0).y)), Math.min(...starts.map(half => (half[half.length - 1] || line0).y))];
                const shared = run.filter(line => line.y >= from - line.size * 0.9 && line.y <= to + line.size * 0.9);
                const count = Math.min(...starts.map(half => half.filter(line => shared.includes(line)).length));
                if (count < 5 || (best && count <= best.count)) return;
                // Below where both columns run, only lines that start where a column does belong to them
                const edges = [Math.min(...shared.map(line => line.x0)),
                    Math.min(...shared.flatMap(line => line.words.filter(word => word.x0 >= x).slice(0, 1).map(word => word.x0)))];
                let end = run.indexOf(shared[shared.length - 1]) + 1;
                while (end < run.length && edges.some(edge => Math.abs(run[end].x0 - edge) <= SAME_POSITION)) end++;
                best = { x, run: run.slice(run.indexOf(shared[0]), end), count };
            };
            for (const line of lines) {
                if (line.words.some(word => word.x0 < x + 4 && word.x1 > x - 4)) {
                    consider();
                    run = [];
                } else {
                    run.push(line);
                }
            }
            consider();
        }
        if (!best) return whole;

        const side = isSide => best.run.map(line => {
            const words = line.words.filter(isSide);
            return words.length > 0 ? this.lineOf(words, line.y, line.size) : null;
        }).filter(Boolean);
        const sides = [side(word => word.x1 <= best.x), side(word => word.x0 >= best.x)];
        const areas = sides.map(half => ({ ...area, left: Math.min(...half.map(line => line.x0)), right: Math.max(...half.map(line => line.x1)) }));
        const isProse = sides.every((half, i) => {
            const width = areas[i].right - areas[i].left;
            const full = half.filter(line => line.x1 - line.x0 > width * 0.75 && line.words.length > 2);
            return width > page.width * 0.15 && half.length >= 5 && full.length > half.length * 0.5;
        });
        if (!isProse) return whole;

        if (depth === 0) this.addFinding('pdfColumns', sides[1][0].text, page.number);
        const start = lines.indexOf(best.run[0]);
        const before = lines.slice(0, start);
        const after = lines.slice(start + best.run.length);
        const regions = [
            ...(before.length > 0 ? this.splitColumns(before, area, page, depth) : []),
            ...sides.flatMap((half, i) => this.splitColumns(half, areas[i], page, depth + 1)),
            ...(after.length > 0 ? this.splitColumns(after, area, page, depth) : [])
        ];
        // Read in this order, from where the first of them starts
        regions.forEach((region, i) => { region.order = lines[0].y - lines[0].size + i / 1000; });
        return regions;
    }

    // ---- Paragraphs ----------------------------------------------------------------------------

    /**
     * Mark the gaps in lines that a tab made: much wider than a space, or a wide gap whose text lines
     * up with other lines' (the names after "DAVACI :" and "VEKİLİ :")
     */
    markTabs(lines, area) {
        const wide = [];
        for (const line of lines) {
            const gaps = line.words.slice(1).map(word => word.gap);
            // Without the gap after a list marker, which is often wider
            const between = gaps.length > 1 && LIST_MARKER.test(line.words[0].text) ? gaps.slice(1) : gaps;
            line.usualGap = median(between.filter(gap => gap < line.size * 1.2)) || line.size * 0.25;
            // A justified line of few words stretches its spaces, all alike
            line.isStretched = gaps.length > 1 && Math.abs(line.x1 - area.right) <= SAME_POSITION && Math.min(...gaps) > Math.max(...gaps) * 0.6;
            if (line.isStretched) continue;
            for (const word of line.words.slice(1)) {
                if (word.gap > line.size * 0.55) wide.push(word.x0);
            }
        }
        const starts = [...lines.map(line => line.x0).filter(x => x > area.left + 4), ...wide];
        for (const line of lines) {
            line.words.forEach((word, i) => {
                if (i === 0 || line.isStretched) return;
                const previous = line.words[i - 1].text;
                const isLinedUp = starts.filter(x => Math.abs(x - word.x0) <= 1).length > 1;
                const isAfterLabel = previous === ':' || previous.endsWith(':') || word.text.startsWith(':');
                const isAfterMarker = i === 1 && LIST_MARKER.test(previous);
                word.tab = word.gap > Math.max(line.size * 1.6, line.usualGap * 2.5) ||
                    (word.gap > line.size * 0.55 && isLinedUp && (isAfterLabel || word.gap > line.usualGap * 1.8)) ||
                    (isAfterMarker && word.gap > Math.max(line.size * 0.45, line.usualGap * 1.3));
            });
        }
        // A line that starts where text after a tab does belongs to that column, wherever its middle is
        const columns = lines.flatMap(line => line.words.filter(word => word.tab).map(word => word.x0));
        for (const line of lines) line.inColumn = columns.some(x => Math.abs(x - line.x0) <= 1);
    }

    /**
     * Gather lines into paragraphs
     * @returns {Array<Object>} Parsed paragraphs, with their lines, top and bottom
     */
    paragraphs(lines, area, page, order) {
        const groups = [];
        for (const line of lines) {
            const group = groups[groups.length - 1];
            if (group && this.continues(group, line, area)) group.push(line);
            else groups.push([line]);
        }
        const paragraphs = this.mergeCentered(groups, area).map((group, i) => {
            const paragraph = this.paragraphOf(group.lines, group.area || area, page);
            if (order !== undefined) paragraph.order = order + i / 1e6;
            return paragraph;
        });
        // A paragraph of one line that starts where the longer ones' first lines do is indented like them
        const usual = median(paragraphs.filter(({ lines, leftIndent, firstLineIndent }) => lines.length > 1 && !leftIndent && firstLineIndent > 0)
            .map(paragraph => paragraph.firstLineIndent));
        for (const paragraph of paragraphs) {
            if (usual === 0 || paragraph.lines.length > 1 || paragraph.alignment !== 'left' || paragraph.firstLineIndent ||
                Math.abs((paragraph.leftIndent || 0) - usual) > SAME_POSITION) continue;
            paragraph.firstLineIndent = usual;
            paragraph.leftIndent = 0;
        }
        return paragraphs;
    }

    /**
     * Give a block of short lines centered on each other, away from the middle of the page (a
     * signature block), the area they are centered in
     */
    mergeCentered(groups, area) {
        const middleOf = line => (line.x0 + line.x1) / 2;
        const middle = (area.left + area.right) / 2;
        return groups.map((group, i) => {
            const result = { lines: group };
            if (group.length > 1) return result;
            const line = group[0];
            const center = middleOf(line);
            if (Math.abs(center - middle) <= 4 || line.x1 - line.x0 > (area.right - area.left) * 0.6 || line.x0 < area.left + 20 ||
                line.words.some(word => word.tab)) return result;
            // The short lines above and below with the same middle; some start further in than others
            const block = [line];
            for (const step of [-1, 1]) {
                for (let k = i + step, from = line; groups[k] && groups[k].length === 1; k += step) {
                    const next = groups[k][0];
                    if (Math.abs(middleOf(next) - center) > SAME_POSITION || Math.abs(next.y - from.y) > line.size * 4) break;
                    block.push(next);
                    from = next;
                }
            }
            const isCentered = Math.max(...block.map(other => other.x0)) - Math.min(...block.map(other => other.x0)) > 1.5;
            if (isCentered) {
                const reach = Math.min(center - area.left, area.right - center);
                result.area = { ...area, block: { left: center - reach, right: center + reach } };
            }
            return result;
        });
    }

    /**
     * Whether a line carries on the paragraph above it. A line that could have held the next word
     * was ended on purpose, so the next one starts a paragraph.
     * @param {Array<Object>} group - The paragraph's lines so far
     * @param {Object} line - The next line
     * @param {Object} area - The text area
     * @param {boolean} [acrossPages] - The line starts another page, so the distance says nothing
     */
    continues(group, line, area, acrossPages = false) {
        const last = group[group.length - 1];
        const first = group[0];
        if (Math.abs(last.size - line.size) > 1) return false;
        if (!acrossPages) {
            const pitch = line.y - last.y;
            const usual = group.length > 1 ? last.y - group[group.length - 2].y : area.pitchOf(line.size);
            if (pitch > Math.max(usual, line.size * SINGLE_LINE) * 1.3 || pitch <= 0) return false;
        }
        // Would the next word have fit?
        const next = line.words[0];
        const space = Math.min(last.usualGap || last.size * 0.25, last.size * 0.4);
        const needed = space + next.x1 - next.x0;
        // A word split by a hyphen goes on, however short the line is
        const isSplit = this.isBrokenWord(last.words[last.words.length - 1].text, next.text);
        if (!isSplit && last.x1 + needed < area.right - 1.5) return false;
        // A centered line has room on both sides, and a right-aligned one on its left
        const isCentered = !last.inColumn && this.isCenteredIn(last, area) && this.isCenteredIn(line, area);
        const width = area.right - area.left;
        const isRight = Math.abs(last.x1 - area.right) <= SAME_POSITION && last.x0 > area.left + width * 0.3 &&
            (Math.abs(last.x0 - line.x0) > SAME_POSITION || last.x0 > area.left + width * 0.6);
        if (!isSplit && isCentered && needed < last.x0 - area.left + area.right - last.x1 - 3) return false;
        if (!isSplit && isRight && needed < last.x0 - area.left - 3) return false;

        const isMarker = LIST_MARKER.test(next.text) && line.words.length > 1;
        const startsWithMarker = LIST_MARKER.test(first.words[0].text) && first.words.length > 1;
        if (isMarker && (startsWithMarker || Math.abs(line.x0 - last.x0) > SAME_POSITION || last.x1 < area.right - last.size * 2)) return false;

        if (group.length === 1) {
            if (line.x0 <= first.x0 + SAME_POSITION) return true; // Level, or the first line is indented
            // Further in than the first line: a hanging indent, under text that follows a marker or a tab
            return first.words.some((word, i) => i > 0 && Math.abs(word.x0 - line.x0) <= SAME_POSITION * 1.5 &&
                (word.tab || i === 1 && startsWithMarker));
        }
        return Math.abs(line.x0 - group[1].x0) <= SAME_POSITION * 1.5;
    }

    /** Whether a line sits in the middle between an area's edges, or of the page, with room on both sides */
    isCenteredIn(line, { left, right, middle = null }) {
        const isAt = x => Math.abs((line.x0 + line.x1) / 2 - x) <= Math.max(3, (right - left) * 0.008);
        return (isAt((left + right) / 2) || (middle !== null && isAt(middle))) && line.x0 > left + 8 && line.x1 < right - 8;
    }

    /**
     * A paragraph from its lines: its text, and the layout that puts it back where it was
     */
    paragraphOf(lines, area, page) {
        const block = area.block;
        const { left, right } = block || area;
        const first = lines[0];
        const last = lines[lines.length - 1];
        const width = right - left;
        const paragraph = {
            type: 'paragraph', runs: this.runsOf(lines, page), lines,
            top: first.y - first.size, bottom: last.y + last.size * 0.25
        };

        const hasTabs = lines.some(line => line.words.some(word => word.tab));
        const isCentered = !hasTabs && !first.inColumn && lines.every(line => this.isCenteredIn(line, block || area));
        const isRight = !hasTabs && !isCentered && lines.every(line => Math.abs(line.x1 - right) <= SAME_POSITION) &&
            lines.every(line => line.x0 > left + width * 0.3);
        const rest = lines.slice(1);
        const isJustified = lines.length > 1 && lines.slice(0, -1).every(line => Math.abs(line.x1 - right) <= SAME_POSITION);
        const isWideSingle = lines.length === 1 && !hasTabs && area.justified && first.x0 < left + width * 0.2 && first.x1 - first.x0 > width * 0.5;

        if (isCentered) {
            paragraph.alignment = 'center';
            if (block) {
                paragraph.leftIndent = Math.max(0, Math.round(left - area.left));
                paragraph.rightIndent = Math.max(0, Math.round(area.right - right));
            }
        } else if (isRight) {
            paragraph.alignment = 'right';
        } else {
            paragraph.alignment = isJustified || isWideSingle ? 'justify' : 'left';
            const start = rest.length > 0 ? Math.min(...rest.map(line => line.x0)) : first.x0;
            const indent = value => (value > SAME_POSITION ? Math.round(value) : 0);
            paragraph.leftIndent = indent(start - area.left);
            const firstLine = Math.round(first.x0 - area.left) - paragraph.leftIndent;
            if (Math.abs(firstLine) > SAME_POSITION) paragraph.firstLineIndent = firstLine;
        }

        if (hasTabs) {
            // Exactly the stops its text was at, so nothing depends on the editor's own
            const stops = new Map();
            for (const line of lines) {
                line.words.forEach((word, i) => {
                    if (!word.tab) return;
                    const next = line.words.slice(i + 1).findIndex(other => other.tab);
                    const end = line.words[next < 0 ? line.words.length - 1 : i + next].x1;
                    const atRight = Math.abs(end - area.right) <= SAME_POSITION && next < 0 && word.x0 > area.left + (area.right - area.left) * 0.5;
                    const position = Math.round(((atRight ? area.right : word.x0) - area.left) * 10) / 10;
                    if (position > 0) stops.set(position, { position, alignment: atRight ? 2 : 0, leader: 0 });
                });
            }
            paragraph.tabStops = [...stops.values()].sort((a, b) => a.position - b.position)
                .filter((stop, i, all) => i === 0 || stop.position - all[i - 1].position > 1);
            paragraph.positionalTabStops = true;
        }

        const pitch = lines.length > 1 ? median(lines.slice(1).map((line, i) => line.y - lines[i].y).filter(value => value > 0)) : area.pitchOf(first.size);
        const spacing = pitch / (first.size * SINGLE_LINE);
        const common = [1, 1.15, 1.5, 2].find(value => Math.abs(value - spacing) <= 0.06);
        paragraph.lineSpacing = Math.max(1, Math.min(3, common || Math.round(spacing * 20) / 20));
        paragraph.markRun = { fontFamily: this.familyOf(paragraph), fontSize: halfPoint(first.size) };
        return paragraph;
    }

    /**
     * A line with its words, and their letters, in reading order. Words stand left to right on the
     * page, which for Hebrew and Arabic is backwards; the columns between tabs keep their places.
     */
    readLine(line, page) {
        if (!RIGHT_TO_LEFT.test(line.text)) return line;
        // An Arabic name in a Turkish document doesn't turn its sentence around
        if (page.rightToLeft === undefined) {
            const letters = page.chars.filter(char => /\p{L}/u.test(char.text));
            page.rightToLeft = letters.filter(char => RIGHT_TO_LEFT.test(char.text)).length > letters.length / 2;
        }
        const words = [];
        for (let start = 0; start < line.words.length;) {
            let end = start + 1;
            while (end < line.words.length && !line.words[end].tab) end++;
            // A vowel mark goes with the letter it stands over
            const items = [];
            line.words.slice(start, end).forEach((word, i) => {
                if (i > 0) items.push({ text: ' ' });
                const letters = word.chars.filter(char => !/^\p{M}+$/u.test(char.text)).map(char => ({ text: char.text, chars: [char] }));
                for (const mark of word.chars.filter(char => /^\p{M}+$/u.test(char.text))) {
                    const distance = ({ chars: [char] }) => Math.abs(char.x0 + char.x1 - mark.x0 - mark.x1);
                    if (letters.length === 0) letters.push({ text: mark.text, chars: [mark] });
                    else letters.reduce((nearest, letter) => (distance(letter) < distance(nearest) ? letter : nearest)).chars.push(mark);
                }
                items.push(...letters);
            });
            let word = { chars: [], tab: line.words[start].tab };
            words.push(word);
            for (const item of inReadingOrder(items, page.rightToLeft)) {
                if (item.chars) word.chars.push(...item.chars);
                else words.push(word = { chars: [], tab: false });
            }
            start = end;
        }
        for (const word of words) word.text = word.chars.map(char => char.text).join('');
        return { ...line, words };
    }

    /**
     * The runs of some lines: letters of one format together, a space between words, a tab where
     * one was, and a word broken over two lines put back together
     */
    runsOf(positioned, page) {
        const lines = positioned.map(line => this.readLine(line, page));
        const runs = [];
        const push = (text, format) => {
            const run = runs[runs.length - 1];
            if (run && run.type === 'text' && run.key === format.key) run.text += text;
            else runs.push({ type: 'text', text, ...format });
        };
        let format = null;
        lines.forEach((line, lineIndex) => {
            line.words.forEach((word, i) => {
                if (i > 0 && word.tab) {
                    runs.push({ type: 'tab' });
                } else if (i > 0 || lineIndex > 0) {
                    const previous = i > 0 ? null : lines[lineIndex - 1].words.slice(-1)[0].text;
                    if (previous === null || !this.isBrokenWord(previous, word.text)) {
                        // A space is underlined or struck only when the words on both sides are
                        const next = this.formatOf(word.chars[0], line);
                        push(' ', format.key === next.key ? format : this.plain(next));
                    } else {
                        const run = runs[runs.length - 1];
                        const removed = /[-\u00AD]$/.test(run.text) ? run.text.slice(0, -1) : run.text;
                        this.addFinding('pdfHyphenation', `${previous}${word.text} → ${previous.slice(0, -1)}${word.text}`, page.number);
                        run.text = removed;
                    }
                }
                for (const char of word.chars) {
                    format = this.formatOf(char, line);
                    if (char.picture) runs.push(this.imageRun(char.picture));
                    else push(char.text, format);
                }
            });
        });
        return runs.filter(run => run.type !== 'text' || run.text !== '').map(({ key, ...run }) => (
            run.type === 'text' ? { ...run, text: run.text.replace(/\u00AD/g, '').normalize('NFC') } : run));
    }

    /**
     * Whether a word at the end of a line was broken by a hyphen: letters before it, and small
     * letters after. "e-imza" and dates and numbers keep theirs.
     */
    isBrokenWord(end, start) {
        return /\p{L}{2,}[-\u00AD]$/u.test(end) && /^\p{Ll}{2}/u.test(start) && !/[-\u00AD]\p{L}+[-\u00AD]$/u.test(end);
    }

    /** A letter's format as a run's, with a key that is the same for letters of one format */
    formatOf(char, line) {
        // Raised and smaller than the line it is on
        const superscript = char.size < line.size * 0.85 && line.y - char.y > line.size * 0.15;
        // Black, and the near-blacks word processors use for it, are the editor's own text color
        const isBlack = char.color && [1, 3, 5].every(i => parseInt(char.color.substring(i, i + 2), 16) <= 0x40);
        const color = char.color && !isBlack ? char.color : null;
        const format = {
            fontFamily: char.font.family,
            fontSize: halfPoint(superscript ? line.size : char.size),
            bold: Boolean(char.bold), italic: Boolean(char.italic),
            underline: Boolean(char.underline), strike: Boolean(char.strike)
        };
        if (superscript) format.superscript = true;
        if (color) format.color = color;
        if (char.background) format.background = char.background;
        return { ...format, key: JSON.stringify(format) };
    }

    plain(format) {
        const { key, ...rest } = format;
        const result = { ...rest, underline: false, strike: false };
        delete result.background;
        delete result.superscript;
        return { ...result, key: JSON.stringify(result) };
    }

    // ---- Tables --------------------------------------------------------------------------------

    /**
     * Find the ruled tables of a page: lines across and down that meet and close at least one box
     * @returns {Array<Object>} { x0, y0, x1, y1, xs, ys, rules, has } - xs and ys: the grid's
     *   positions; has(horizontal, at, from, to): the line drawn along an edge, or null
     */
    findTables(page) {
        const rules = page.rules.filter(rule => rule.to - rule.from > 3);
        const parent = rules.map((rule, i) => i);
        const find = i => (parent[i] === i ? i : (parent[i] = find(parent[i])));
        const meets = (h, v) => v.at >= h.from - RULE_JOIN && v.at <= h.to + RULE_JOIN && h.at >= v.from - RULE_JOIN && h.at <= v.to + RULE_JOIN;
        const across = rules.map((rule, i) => ({ rule, i })).filter(({ rule }) => rule.horizontal);
        const down = rules.map((rule, i) => ({ rule, i })).filter(({ rule }) => !rule.horizontal);
        for (const h of across) {
            for (const v of down) {
                if (meets(h.rule, v.rule)) parent[find(h.i)] = find(v.i);
            }
        }
        const groups = new Map();
        rules.forEach((rule, i) => {
            const root = find(i);
            if (!groups.has(root)) groups.set(root, []);
            groups.get(root).push(rule);
        });

        const tables = [];
        for (const group of groups.values()) {
            const h = group.filter(rule => rule.horizontal);
            const v = group.filter(rule => !rule.horizontal);
            if (h.length < 2 || v.length < 1) continue;
            const ys = clusterPositions(h.map(rule => rule.at), RULE_JOIN);
            let xs = clusterPositions(v.map(rule => rule.at), RULE_JOIN);
            // A table open at its sides ends where its lines across do
            const [from, to] = [median(h.map(rule => rule.from)), median(h.map(rule => rule.to))];
            if (from < xs[0] - 10) xs = [from, ...xs];
            if (to > xs[xs.length - 1] + 10) xs = [...xs, to];
            if (ys.length < 2 || xs.length < 2) continue;
            const table = { x0: xs[0], x1: xs[xs.length - 1], y0: ys[0], y1: ys[ys.length - 1], xs, ys, rules: new Set(group) };
            if (boxWidth(table) < 20 || boxHeight(table) < 8) continue;
            // A frame around the page is decoration
            if (xs.length === 2 && ys.length === 2 && boxWidth(table) > page.width * 0.8 && boxHeight(table) > page.height * 0.75) {
                this.addFinding('pdfDrawings', '', page.number);
                continue;
            }
            // A drawing of lines (a chart) has far more of them than cells with text
            if ((xs.length - 1) * (ys.length - 1) > 4000 || xs.length > MAX_TABLE_COLUMNS + 1) continue;
            table.has = (horizontal, at, start, end) => {
                const along = (horizontal ? h : v).filter(rule => Math.abs(rule.at - at) <= RULE_JOIN && rule.to > start && rule.from < end);
                const covered = sum(this.joinSpans(along.map(rule => [Math.max(rule.from, start), Math.min(rule.to, end)])));
                return covered > (end - start) * 0.6 ? along.reduce((a, b) => (b.thickness > a.thickness ? b : a)) : null;
            };
            tables.push(table);
        }
        // A table inside another's cell isn't told apart: the outer one is kept
        return tables.filter(table => !tables.some(other => other !== table && boxArea(other) > boxArea(table) &&
            table.x0 >= other.x0 - 1 && table.x1 <= other.x1 + 1 && table.y0 >= other.y0 - 1 && table.y1 <= other.y1 + 1))
            .sort((a, b) => a.y0 - b.y0);
    }

    /** The lengths some spans cover, overlaps counted once */
    joinSpans(spans) {
        const lengths = [];
        let end = -Infinity;
        for (const [from, to] of spans.sort((a, b) => a[0] - b[0])) {
            if (to <= end) continue;
            lengths.push(to - Math.max(from, end));
            end = to;
        }
        return lengths;
    }

    /**
     * A parsed table from a ruled grid and the words in it. Grid squares with no line between them
     * are one cell.
     */
    tableOf(table, content, page) {
        const { xs, ys } = table;
        const [columns, rowCount] = [xs.length - 1, ys.length - 1];
        const owner = Array.from({ length: rowCount }, () => Array(columns).fill(null));
        const cells = [];
        for (let row = 0; row < rowCount; row++) {
            for (let column = 0; column < columns; column++) {
                if (owner[row][column]) continue;
                // Grow right, then down, while no line is in the way
                let right = column + 1;
                while (right < columns && !owner[row][right] && !table.has(false, xs[right], ys[row], ys[row + 1])) right++;
                let bottom = row + 1;
                const isOpen = at => {
                    for (let k = column; k < right; k++) {
                        if (owner[at][k] || table.has(true, ys[at], xs[k], xs[k + 1])) return false;
                        if (k > column && table.has(false, xs[k], ys[at], ys[at + 1])) return false;
                    }
                    return true;
                };
                while (bottom < rowCount && isOpen(bottom)) bottom++;
                const cell = { row, column, right, bottom, x0: xs[column], x1: xs[right], y0: ys[row], y1: ys[bottom], letters: [] };
                for (let r = row; r < bottom; r++) for (let c = column; c < right; c++) owner[r][c] = cell;
                cells.push(cell);
            }
        }

        const indexOf = (positions, value) => {
            let i = 0;
            while (i < positions.length - 2 && value >= positions[i + 1]) i++;
            return i;
        };
        for (const { word } of content) {
            for (const char of word.chars) {
                const [x, y] = [(char.x0 + char.x1) / 2, char.y - char.size / 3];
                if (x < table.x0 - 1 || x > table.x1 + 1 || y < table.y0 - 1 || y > table.y1 + 1) continue;
                owner[indexOf(ys, y)][indexOf(xs, x)].letters.push(char);
            }
            // The spaces between words went with the lines; their gaps bring them back
        }

        const line = rule => (rule ? { val: 'single', size: Math.max(2, Math.round(rule.thickness * 8)), color: rule.color.slice(1) } : null);
        for (const cell of cells) {
            cell.borders = {
                top: line(table.has(true, cell.y0, cell.x0, cell.x1)), bottom: line(table.has(true, cell.y1, cell.x0, cell.x1)),
                left: line(table.has(false, cell.x0, cell.y0, cell.y1)), right: line(table.has(false, cell.x1, cell.y0, cell.y1))
            };
            const fill = page.fills.filter(box => boxArea(intersectBoxes(box, cell)) > boxArea(cell) * 0.7).pop();
            cell.bgColor = fill ? fill.color : null;
            // The cell's own color, which its text needn't repeat
            for (const letter of cell.letters) {
                if (letter.background === cell.bgColor) delete letter.background;
            }
            cell.paragraphs = this.cellParagraphs(cell, page);
        }

        const rows = [];
        for (let row = 0; row < rowCount; row++) {
            const parsed = [];
            for (let column = 0; column < columns;) {
                const cell = owner[row][column];
                const isFirst = cell.row === row;
                const spansRows = cell.bottom - cell.row > 1;
                const entry = {
                    type: 'cell', colspan: cell.right - cell.column, bgColor: cell.bgColor, vAlign: cell.vAlign || 'top',
                    borders: cell.borders, paragraphs: isFirst ? cell.paragraphs : [{ type: 'paragraph', runs: [] }],
                    box: cell
                };
                if (isFirst) cell.entry = entry;
                if (spansRows && isFirst) entry.vMergeStart = true;
                if (spansRows && !isFirst) entry.vMergeContinue = true;
                parsed.push(entry);
                column = cell.right;
            }
            rows.push({ type: 'row', cells: parsed });
        }
        return {
            type: 'table', rows, source: table, xs, top: table.y0, bottom: table.y1,
            columnWidths: xs.slice(1).map((x, i) => Math.round((x - xs[i]) * 10) / 10)
        };
    }

    /** A cell's paragraphs, with their alignment in it; sets the cell's vertical alignment */
    cellParagraphs(cell, page) {
        const lines = this.buildLines(cell.letters);
        if (lines.length === 0) return [{ type: 'paragraph', runs: [], markRun: { fontFamily: 'Times New Roman', fontSize: halfPoint(page.area.size) } }];
        // The space inside the cell's edges, as its fullest line leaves it
        const padding = Math.max(0, Math.min(8, Math.min(...lines.map(line => line.x0)) - cell.x0, cell.x1 - Math.max(...lines.map(line => line.x1))));
        const inset = Math.min(5.4, Math.max(padding, 1.5));
        const area = { ...page.area, left: cell.x0 + inset, right: cell.x1 - inset, justified: false };
        this.markTabs(lines, area);
        const above = lines[0].y - lines[0].size * 0.9 - cell.y0;
        const below = cell.y1 - lines[lines.length - 1].y - lines[lines.length - 1].size * 0.25;
        if (above > 5 && Math.abs(above - below) <= Math.max(3, above * 0.35)) cell.vAlign = 'center';
        else if (above > 8 && above > below * 2.5) cell.vAlign = 'bottom';

        return this.paragraphs(lines, area, page).map(paragraph => {
            const result = { ...paragraph, spaceBefore: 0 };
            const width = area.right - area.left;
            const [slackLeft, slackRight] = [
                Math.min(...paragraph.lines.map(line => line.x0)) - cell.x0, cell.x1 - Math.max(...paragraph.lines.map(line => line.x1))];
            if (result.alignment === 'left' && !result.tabStops) {
                if (Math.abs(slackLeft - slackRight) <= 3 && slackLeft > 8) result.alignment = 'center';
                else if (slackRight <= 7 && slackLeft > Math.max(12, width * 0.2) && paragraph.lines.length === 1) result.alignment = 'right';
            }
            if (result.alignment !== 'left' && result.alignment !== 'justify') {
                result.leftIndent = 0;
                delete result.firstLineIndent;
            } else if (result.leftIndent <= 6) {
                result.leftIndent = 0;
            }
            return result;
        });
    }

    cellAt(block, picture) {
        const [x, y] = [(picture.x0 + picture.x1) / 2, (picture.y0 + picture.y1) / 2];
        for (const row of block.rows) {
            for (const { box, vMergeContinue } of row.cells) {
                if (!vMergeContinue && x > box.x0 && x < box.x1 && y > box.y0 && y < box.y1) return box.entry;
            }
        }
        return null;
    }

    /** Whether two tables, one at the foot of a page and one at the top of the next, have the same columns */
    sameColumns(a, b) {
        return a.xs.length === b.xs.length && a.xs.every((x, i) => Math.abs(x - b.xs[i]) <= SAME_POSITION * 1.5);
    }

    /** Carry a table on over a page: its rows follow, less the header row Word repeats on each page */
    joinTables(table, next) {
        const textOf = row => row.cells.map(cell => cell.paragraphs.map(paragraph => paragraph.runs.map(run => run.text || '').join('')).join('\n')).join('\t');
        const header = textOf(table.rows[0]);
        if (header.trim() !== '' && next.rows.length > 1 && textOf(next.rows[0]) === header) {
            table.rows[0].header = true;
            next.rows.shift();
        }
        table.rows.push(...next.rows);
        table.bottom = next.bottom;
    }

    // ---- Pictures and the finished document ----------------------------------------------------

    imageRun(picture, scale = 1) {
        return { type: 'image', data: picture.data, width: halfPoint(boxWidth(picture) * scale), height: halfPoint(boxHeight(picture) * scale) };
    }

    /**
     * Gather pictures that stand level with each other, side by side
     * @returns {Array<Array<Object>>} Groups, from the top down, each from left to right
     */
    levelPictures(pictures) {
        const groups = [];
        for (const picture of [...pictures].sort((a, b) => a.y0 - b.y0)) {
            const group = groups.find(others => others.every(other => (other.x1 <= picture.x0 + 1 || other.x0 >= picture.x1 - 1) &&
                Math.min(other.y1, picture.y1) - Math.max(other.y0, picture.y0) > Math.min(boxHeight(other), boxHeight(picture)) * 0.6 &&
                Math.max(boxHeight(other), boxHeight(picture)) < Math.min(boxHeight(other), boxHeight(picture)) * 3));
            if (group) group.push(picture);
            else groups.push([picture]);
        }
        return groups.map(group => group.sort((a, b) => a.x0 - b.x0));
    }

    /** A paragraph holding a picture, or several side by side at tab stops, placed across the page as they were */
    pictureParagraph(group, area) {
        const width = area.right - area.left;
        const picture = { ...group.reduce(unionBoxes), data: group[0].data };
        const scale = Math.min(1, width / boxWidth(picture));
        const paragraph = {
            type: 'paragraph', alignment: 'left', top: picture.y0, bottom: picture.y1, runs: [this.imageRun(group[0], scale)]
        };
        if (group.length > 1) {
            const start = scale === 1 ? Math.max(0, Math.round(picture.x0 - area.left)) : 0;
            if (start > 8) paragraph.leftIndent = start;
            paragraph.tabStops = group.slice(1).map(other => ({
                position: Math.round(((paragraph.leftIndent || 0) + (other.x0 - picture.x0) * scale) * 10) / 10, alignment: 0, leader: 0 }));
            paragraph.positionalTabStops = true;
            for (const other of group.slice(1)) paragraph.runs.push({ type: 'tab' }, this.imageRun(other, scale));
            return paragraph;
        }
        const [before, after] = [picture.x0 - area.left, area.right - picture.x1];
        if (scale === 1 && before > 8) {
            if (Math.abs(before - after) <= 6) paragraph.alignment = 'center';
            else if (after <= 4) paragraph.alignment = 'right';
            else paragraph.leftIndent = Math.round(before);
        }
        return paragraph;
    }

    /** Leave out what only the parser used, and size pages written as pictures to the paper */
    finishElement(element, pageSetup) {
        if (element.type === 'pageBreak') return element;
        const paperHeight = pageSetup.landscape ? A4_POINTS[0] : A4_POINTS[1];
        // The line a picture stands on needs some room below it
        const height = paperHeight - pageSetup.topMargin - pageSetup.bottomMargin - 16;
        if (element.type === 'pagePicture') {
            const { picture } = element.page;
            const paper = pageSetup.landscape ? [A4_POINTS[1], A4_POINTS[0]] : A4_POINTS;
            const room = [paper[0] - pageSetup.leftMargin - pageSetup.rightMargin - 1,
                height];
            const scale = Math.min(1, room[0] / boxWidth(picture), room[1] / boxHeight(picture));
            return {
                type: 'paragraph', alignment: 'center',
                runs: [{ type: 'image', data: picture.data, width: Math.floor(boxWidth(picture) * scale), height: Math.floor(boxHeight(picture) * scale) }]
            };
        }
        if (element.type === 'table') {
            return {
                type: 'table', columnWidths: element.columnWidths,
                rows: element.rows.map(row => ({
                    ...row,
                    cells: row.cells.map(({ box, ...cell }) => ({ ...cell, paragraphs: cell.paragraphs.map(paragraph => this.finishElement(paragraph, pageSetup)) }))
                }))
            };
        }
        const { lines, top, bottom, order, page, ...paragraph } = element;
        const tallest = Math.max(0, ...paragraph.runs.map(run => (run.type === 'image' ? run.height : 0)));
        if (tallest <= height) return paragraph;
        const scale = height / tallest;
        return {
            ...paragraph,
            runs: paragraph.runs.map(run => (run.type === 'image' ? { ...run, width: halfPoint(run.width * scale), height: halfPoint(run.height * scale) } : run))
        };
    }

    /** Report the fonts whose name the PDF doesn't give, with the one written instead */
    reportFonts(pages) {
        const reported = new Set();
        for (const page of pages) {
            for (const { font } of page.chars) {
                if (font.known || reported.has(font.id)) continue;
                reported.add(font.id);
                this.addFinding('pdfFonts', `${font.name || '?'} → ${font.family}`);
            }
        }
    }
}
