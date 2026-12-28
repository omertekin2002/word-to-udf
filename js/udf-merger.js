/**
 * UDF Merger Module
 * Joins several .udf files into one. The files are merged as they are, element by element, so what
 * the UYAP editor wrote into them stays: nothing is converted or rebuilt.
 *
 * A UDF keeps all its text in one pool (<content>), header first, then the body, then the footer,
 * and every element points at its part of the pool with startOffset and length. Merging puts the
 * bodies' text one after another, between the first file's header and footer, and points each
 * element at where its text went.
 *
 * A UDF has one page setup, one header and one footer. The first file's are kept for the whole
 * document, and what the other files had is reported. What a file laid out on a wider page would lose past
 * the edge of the first file's is brought to its width. Pictures lose their metadata, as Word's do.
 */

// What a merge failure is called in the console; app strings have the message for each code
const MERGE_FAILURES = {
    notUdf: 'Not a UDF: no content.xml with a <template>',
    damaged: 'The UDF is damaged: its content.xml cannot be read',
    tooLarge: 'The UDF is too large to merge in the browser'
};

// The notes a merge can have, in the order they are listed
const MERGE_FINDING_CODES = ['mergeSignatures', 'mergeHeaders', 'mergeOffsets', 'mergeUnshownText', 'mergeParts', 'mergePageSetup', 'mergeFitted', 'mergeBackground', 'mergeDefaultFont'];

// The <pageFormat> attributes that lay out the page, with what the format documents for one left out
const PAGE_FORMAT_DEFAULTS = {
    mediaSizeName: '1', leftMargin: '42.52', rightMargin: '28.35', topMargin: '14.17', bottomMargin: '14.17', paperOrientation: '1',
    headerFOffset: '20.0', footerFOffset: '20.0'
};
// The <bgImage> attributes that place its picture on the page
const BACKGROUND_MARGINS = ['bgImageUpMargin', 'bgImageBottomMargin', 'bgImageLeftMargin', 'bgImageRigtMargin'];
// The attributes that format text, on a <style> or on the text itself
const TEXT_ATTRIBUTES = ['family', 'size', 'bold', 'italic', 'underline', 'strikethrough', 'superscript', 'subscript', 'foreground', 'background'];
// What the editor shows where no color is given: black on white
const PLAIN_COLORS = { foreground: '-16777216', background: '-1' };
// The font the format documents for text nothing sets one for
const DEFAULT_FONT = { family: 'Times New Roman', size: '11' };
// The attributes of a header or footer that don't change how it looks, and those its text is resolved from
const UNSEEN_ATTRIBUTES = new Set(['startOffset', 'length', 'resolver', 'style', 'name', 'description', 'FONT_ATTRIBUTE_KEY', 'ListId',
    'tableName', 'rowName']);
// Text that shows nothing: blanks, and the zero-width space that stands for an empty paragraph
const BLANK = /^[\s\u200B]*$/;
// How far two margins may differ and still be the same, in points
const PAGE_FORMAT_TOLERANCE = 0.5;
// How far something may reach past its room and still count as fitting, in points: only rounding
const FIT_TOLERANCE = 1;
// The room a picture as high as the page needs for the rest of its line, in points: without it the
// picture could go to a page of its own and leave an empty one before it
const PICTURE_LINE_ROOM = 16;

/**
 * An Error for a merge failure the page explains to the user
 * @param {string} code - A MERGE_FAILURES key
 * @param {string} file - The file's name
 * @returns {Error}
 */
function mergeFailure(code, file) {
    const error = new Error(`${MERGE_FAILURES[code]} (${file})`);
    error.code = code;
    error.file = file;
    return error;
}

/**
 * What to call each file of a merge: its name, after its place in the list when another has the same one
 * @param {Array<{name: string}>} files
 * @returns {string[]}
 */
function mergeFileNames(files) {
    return files.map(({ name }, i) => (files.some((other, j) => j !== i && other.name === name) ? `${i + 1}. ${name}` : name));
}

/** Decode content.xml, or refuse a file with bytes that stand for no character: its letters would be lost unseen */
function decodeUdfXml(bytes, file) {
    const { text, damaged } = decodeXml(bytes);
    if (damaged) throw mergeFailure('damaged', file);
    return text;
}

/**
 * The stretches of text that spans cover, in order, with those that touch or overlap joined
 * @param {Array<{start: number, end: number}>} spans
 * @returns {Array<{start: number, end: number}>}
 */
function joinedSpans(spans) {
    const joined = [];
    for (const { start, end } of spans.filter(span => span.end > span.start).sort((a, b) => a.start - b.start)) {
        const last = joined[joined.length - 1];
        if (last && start <= last.end) last.end = Math.max(last.end, end);
        else joined.push({ start, end });
    }
    return joined;
}

/** What is left of some stretches without others; both as joinedSpans gives them */
function withoutSpans(stretches, others) {
    const left = [];
    let next = 0;
    for (const { start, end } of stretches) {
        let from = start;
        while (next < others.length && others[next].end <= from) next++;
        for (let i = next; i < others.length && others[i].start < end; i++) {
            if (others[i].start > from) left.push({ start: from, end: others[i].start });
            from = Math.max(from, others[i].end);
            next = i;
        }
        if (from < end) left.push({ start: from, end });
    }
    return left;
}

/** How many items at the start of a list pass a test that no item after them does */
function leadingCount(items, passes) {
    let low = 0;
    for (let high = items.length; low < high;) {
        const middle = (low + high) >> 1;
        if (passes(items[middle])) low = middle + 1;
        else high = middle;
    }
    return low;
}

/** The last of some stretches, in order, that starts at a position or before it, if any does */
const stretchAt = (stretches, position) => stretches[leadingCount(stretches, ({ start }) => start <= position) - 1];

/** An element's direct children with a tag name, or all of them */
const childrenNamed = (element, name = null) => Array.from(element.children).filter(child => name === null || child.tagName === name);

class UdfMerger {
    /**
     * Merge .udf files, in order
     * @param {Array<Blob>} files - Browser Files, or Buffers with a name in the tests
     * @param {Object} [options]
     * @param {boolean} [options.pageBreaks] - Start each file after the first on a new page
     * @returns {Promise<{blob: Blob, xml: string, findings: Array<{code: string, files: Array<string>}>}>}
     *   findings: what the merged document doesn't keep, with the files it was in
     */
    async merge(files, { pageBreaks = true } = {}) {
        this.findings = new Map();
        this.totalBytes = 0;
        this.cleanedPictures = new Map();
        const documents = [];
        const names = mergeFileNames(files);
        for (const [index, file] of files.entries()) documents.push(await this.read(file, index, names[index]));

        const xml = this.mergeDocuments(documents, pageBreaks);
        const zip = new JSZip();
        zip.file('content.xml', xml);
        const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
        const findings = MERGE_FINDING_CODES.filter(code => this.findings.has(code))
            .map(code => ({ code, files: Array.from(this.findings.get(code), document => document.name) }));
        return { blob, xml, findings };
    }

    /** Record that a file had something the merged document doesn't keep, once per file */
    addFinding(code, document) {
        if (!this.findings.has(code)) this.findings.set(code, new Set());
        this.findings.get(code).add(document);
    }

    /**
     * Read a file's content.xml: from the ZIP a UDF is, or the bare XML some programs save as .udf
     * @param {Blob} file
     * @param {number} index - Its place in the merge
     * @param {string} name - What to call it (see mergeFileNames)
     * @returns {Promise<Object>} { name, index, xml, template, pool, elements, properties, styles }
     */
    async read(file, index, name) {
        const buffer = typeof file.arrayBuffer === 'function' ? await file.arrayBuffer() : file;
        const bytes = new Uint8Array(buffer.buffer || buffer, buffer.byteOffset || 0, buffer.byteLength);
        const document = { name, index, otherParts: [] };

        let text;
        if (bytes[0] === 0x50 && bytes[1] === 0x4B) {
            text = await this.readZip(buffer, document);
        } else {
            if (bytes.length > MAX_PART_BYTES) throw mergeFailure('tooLarge', name);
            // Another kind of file, such as a renamed PDF, isn't a damaged UDF, whatever its bytes
            if (!/^\uFEFF?\s*</.test(decodeXml(bytes.subarray(0, 1024)).text)) throw mergeFailure('notUdf', name);
            text = decodeUdfXml(bytes, name);
        }

        this.totalBytes += text.length;
        if (this.totalBytes > MAX_TOTAL_BYTES) throw mergeFailure('tooLarge', name);

        // The declaration must come first, and a byte order mark or a blank line before it doesn't parse
        const xml = parseXml(text.replace(/^[\uFEFF\s]+/, ''));
        const template = xml.documentElement;
        if (!template || xml.getElementsByTagName('parsererror').length > 0) throw mergeFailure('damaged', name);
        if (template.tagName !== 'template') throw mergeFailure('notUdf', name);
        const [content] = childrenNamed(template, 'content');
        const [elements] = childrenNamed(template, 'elements');
        if (!content || !elements) throw mergeFailure('damaged', name);
        Object.assign(document, {
            xml, template, pool: content.textContent, elements,
            properties: childrenNamed(template, 'properties')[0] || null,
            styles: childrenNamed(template, 'styles')[0] || null
        });
        // Kept as an element, since the merge may give the style another name
        document.plainStyle = (document.styles && childrenNamed(document.styles, 'style').find(style => style.getAttribute('name') === 'default')) || null;
        this.normalizeOffsets(document);
        this.cleanPictures(document);
        return document;
    }

    /**
     * Take the metadata out of a file's pictures, as a conversion does: where and by whom a photo was taken,
     * comments, thumbnails. A picture that has none, isn't a PNG or JPEG or can't be read stays letter for letter.
     */
    cleanPictures({ elements, properties }) {
        const holders = [...Array.from(elements.getElementsByTagName('image'), image => [image, 'imageData']),
            ...(properties ? childrenNamed(properties, 'bgImage') : []).map(image => [image, 'bgImageData'])];
        for (const [holder, attribute] of holders) {
            const data = holder.getAttribute(attribute);
            if (!data) continue;
            // A letterhead's logo is in every file
            if (!this.cleanedPictures.has(data)) this.cleanedPictures.set(data, this.cleanedPicture(data));
            const cleaned = this.cleanedPictures.get(data);
            if (cleaned !== null) holder.setAttribute(attribute, cleaned);
        }
    }

    /** A picture's data without its metadata, or null when there is none to take out */
    cleanedPicture(data) {
        const bytes = base64ToBytes(data);
        if (!bytes) return null;
        const cleaned = withoutPrivateMetadata(bytes, imageFormat(bytes));
        return cleaned === bytes ? null : arrayBufferToBase64(cleaned);
    }

    async readZip(data, document) {
        const { name } = document;
        let zip;
        try {
            zip = await JSZip.loadAsync(data);
        } catch (error) {
            throw mergeFailure('damaged', name);
        }
        const entries = Object.values(zip.files).filter(entry => !entry.dir);
        const part = zip.file('content.xml') || entries.find(entry => /(^|\/)content\.xml$/i.test(entry.name));
        if (!part) throw mergeFailure('notUdf', name);
        for (const entry of entries) {
            if (entry === part) continue;
            // The e-signature is a file beside content.xml. It signs that file's bytes, so it can't cover the merged one
            if (/\.(?:sgn|p7s|p7m|imz)$/i.test(entry.name)) document.signed = true;
            else if (!/documentproperties\.xml$/i.test(entry.name)) document.otherParts.push(entry.name);
        }

        const declared = declaredSize(part);
        if (declared !== null && declared > MAX_PART_BYTES) throw mergeFailure('tooLarge', name);
        let bytes;
        try {
            bytes = await inflatePart(part, MAX_PART_BYTES, declared);
        } catch (error) {
            throw mergeFailure(error && error.code === 'tooLarge' ? 'tooLarge' : 'damaged', name);
        }
        return decodeUdfXml(bytes, name);
    }

    /**
     * Write the merged content.xml
     * @param {Array<Object>} documents - See read
     * @param {boolean} pageBreaks
     * @returns {string}
     */
    mergeDocuments(documents, pageBreaks) {
        const [first] = documents;
        this.reportLosses(documents);

        const serializer = new XMLSerializer();
        const styles = this.mergeStyles(documents);
        const listIds = new Set();
        const written = [];
        const write = elements => {
            for (const element of elements) written.push(serializer.serializeToString(element));
        };
        const { headers, footers } = this.partsOf(first);
        let footerText = null;
        this.pool = '';
        this.added = null;

        for (const document of documents) {
            const { body } = this.partsOf(document);
            const text = this.textOf(document, document === first);
            this.renumberLists(document, body, listIds);
            if (document === first) {
                const header = this.append(document, text.header);
                const own = this.append(document, text.body);
                this.moveOffsets(headers, [header, own]);
                this.moveOffsets(body, [own, header]);
                write(headers);
                footerText = { stretches: text.footer, homes: [own, header] };
            } else {
                this.fitToPage(document, first);
                this.moveOffsets(body, [this.append(document, text.body)]);
                const previous = this.partsOf(documents[document.index - 1]).body;
                const isBroken = [previous[previous.length - 1], body[0]].some(element => element && element.tagName === 'page-break');
                if (pageBreaks && body.length > 0 && !isBroken) written.push('<page-break />');
            }
            write(body);
        }

        // The first file's footer comes after every body, and its text at the end of the pool
        this.moveOffsets(footers, [this.append(first, footerText.stretches), ...footerText.homes]);
        write(footers);
        return this.write(documents, this.pool, written, styles);
    }

    /** The merged content.xml, with the first file's page setup and settings */
    write(documents, pool, elements, styles) {
        const [first] = documents;
        const attributesOf = (element, ...except) => Array.from(element.attributes)
            .filter(({ name }) => !except.includes(name)).map(({ name, value }) => ` ${name}="${escapeXml(value)}"`).join('');
        // The newest format among the files, since each may use what its own defines
        const formats = documents.map(document => document.template.getAttribute('format_id')).filter(value => value && Number.isFinite(Number(value)));
        const format = formats.sort((a, b) => Number(b) - Number(a))[0] || '1.8';
        const properties = first.properties ? new XMLSerializer().serializeToString(first.properties) : '<properties />';
        return `<?xml version="1.0" encoding="UTF-8" ?>
<template format_id="${escapeXml(format)}"${attributesOf(first.template, 'format_id')}>
<content>${cdata(pool)}</content>
${properties}
<elements${attributesOf(first.elements)}>
${elements.join('\n')}
</elements>
<styles>${styles}</styles>
</template>`;
    }

    /**
     * Split a file into its header, body and footer
     * @returns {{headers: Array<Element>, footers: Array<Element>, body: Array<Element>}} The format
     *   has one header and one footer; a further one is no part of the body either
     */
    partsOf(document) {
        if (!document.parts) {
            const children = childrenNamed(document.elements);
            document.parts = {
                headers: children.filter(element => element.tagName === 'header'),
                footers: children.filter(element => element.tagName === 'footer'),
                body: children.filter(element => element.tagName !== 'header' && element.tagName !== 'footer')
            };
        }
        return document.parts;
    }

    /**
     * Which text of a file's pool is its header's, its body's and its footer's, wherever it stands.
     * What no element points at stays with the body (see hasUnshownText), except blanks after a header's or footer's
     * text, such as the line break that ends its paragraph. Text the body points at too is the body's,
     * unless the header is written (keepsHeader) and holds all of it.
     * @returns {{header: Array, body: Array, footer: Array}} Stretches ({ start, end }), in order
     */
    textOf(document, keepsHeader) {
        const { pool } = document;
        const spansOf = elements => {
            const spans = [];
            for (const element of elements) {
                for (const { start, length } of this.addressed(element)) spans.push({ start, end: start + length });
            }
            return spans;
        };
        const parts = this.partsOf(document);
        const [header, body, footer] = [parts.headers, parts.body, parts.footers].map(elements => joinedSpans(spansOf(elements)));
        const used = joinedSpans([...header, ...body, ...footer]);
        // Each stretch with the blanks after it, up to the next text in use, and for the first those before it
        const withBlanks = stretches => stretches.map(({ start, end }) => {
            const from = start === used[0].start && BLANK.test(pool.slice(0, start)) ? 0 : start;
            const next = used[leadingCount(used, stretch => stretch.end <= end)];
            const limit = next ? Math.max(next.start, end) : pool.length;
            let to = end;
            while (to < limit && BLANK.test(pool[to])) to++;
            return { start: from, end: to };
        });
        // Text of its own to move: not what lies wholly inside a stretch that is written anyway
        const outside = (stretches, ...homes) => stretches.filter(({ start, end }) => !homes.some(home => {
            const holder = stretchAt(home, start);
            return holder && end <= holder.end;
        }));
        const written = joinedSpans(withBlanks(outside(header, body)));
        const own = keepsHeader ? outside(body, written) : body;
        const cut = joinedSpans(withBlanks(withoutSpans(joinedSpans([...header, ...footer]), own)));
        return {
            header: written,
            body: withoutSpans([{ start: 0, end: pool.length }], cut),
            footer: joinedSpans(withBlanks(outside(footer, body, header)))
        };
    }

    /**
     * Whether a file's pool holds text that none of its elements points at, so that nobody sees it in the
     * editor. It is kept, as offsets that are slightly wrong would leave a document's own text so, and
     * reported. Blanks between paragraphs and the character that stands for a picture aren't text.
     */
    hasUnshownText(document) {
        const shown = joinedSpans(this.addressed(document.elements).map(({ start, length }) => ({ start, end: start + length })));
        return withoutSpans([{ start: 0, end: document.pool.length }], shown)
            .some(({ start, end }) => !BLANK.test(document.pool.slice(start, end).replace(/\uFFFC/g, '')));
    }

    /**
     * Add stretches of a file's pool to the merged one, on a new line where they don't go on from
     * what was added last
     * @returns {Array<{start: number, end: number, to: number}>} The stretches, and where each went
     */
    append(document, stretches) {
        return stretches.filter(({ start, end }) => end > start).map(({ start, end }) => {
            const goesOn = this.added && this.added.document === document && this.added.end === start;
            if (this.pool !== '' && !goesOn && !this.pool.endsWith('\n')) this.pool += '\n';
            const to = this.pool.length;
            this.pool += document.pool.slice(start, end);
            this.added = { document, end };
            return { start, end, to };
        });
    }

    /** The elements, from this one down, that point at the pool */
    addressed(element) {
        const all = element.hasAttribute('startOffset') ? [element] : [];
        for (const child of Array.from(element.getElementsByTagName('*'))) {
            if (child.hasAttribute('startOffset')) all.push(child);
        }
        return all.map(item => ({
            item, start: Number.parseInt(item.getAttribute('startOffset'), 10) || 0, length: Number.parseInt(item.getAttribute('length'), 10) || 0
        }));
    }

    /**
     * Point elements at where their text went
     * @param {Array<Element>} elements
     * @param {Array<Array<Object>>} homes - What append returned, in the order to look for the text
     */
    moveOffsets(elements, homes) {
        for (const element of elements) {
            for (const { item, start, length } of this.addressed(element)) {
                let to = null;
                for (const home of homes) {
                    const stretch = stretchAt(home, start);
                    if (stretch && start + length <= stretch.end) {
                        to = stretch.to + start - stretch.start;
                        break;
                    }
                }
                // No text to follow: a place inside text that isn't written, at the next that is
                if (to === null) {
                    const next = homes[0][leadingCount(homes[0], stretch => stretch.start < start)];
                    to = next ? next.to : this.pool.length;
                }
                item.setAttribute('startOffset', String(to));
            }
        }
    }

    /**
     * Count a file's offsets the way the rest of the merge does, in UTF-16 units, and keep them
     * inside its own text, so one that runs past the end can't take in the next file's. The format's
     * documentation counts a character outside the first Unicode plane, such as an emoji, as one,
     * and other programs as two. A file is taken to count the way that fits its elements better.
     */
    normalizeOffsets(document) {
        const { pool } = document;
        const spans = this.addressed(document.elements);
        // The places of those characters, counted in characters
        const wide = Array.from(pool.matchAll(/[\uD800-\uDBFF][\uDC00-\uDFFF]/g), ({ index }, before) => index - before);
        const asUnits = position => position;
        const asCharacters = position => position + leadingCount(wide, place => place < position);
        const countsCharacters = wide.length > 0 &&
            this.misfits(pool, spans, asCharacters) < this.misfits(pool, spans, asUnits);
        const unitsOf = countsCharacters ? asCharacters : asUnits;
        // An empty paragraph at the very end may stand for a line break the pool leaves out
        if (spans.some(({ start, length }) => length > 0 && unitsOf(start) === pool.length)) document.pool += '\n';
        const inPool = position => Math.min(Math.max(position, 0), document.pool.length);
        for (const { item, start, length } of spans) {
            const from = inPool(unitsOf(start));
            const size = Math.max(inPool(unitsOf(start + length)) - from, 0);
            if (from !== start) item.setAttribute('startOffset', String(from));
            if (size !== length) item.setAttribute('length', String(size));
        }
    }

    /**
     * How badly elements fit the pool for one way of counting: how many reach past its end, start or
     * end at half a character, are a tab or picture over another one, or start a paragraph with the
     * line break that ends the one before, and how many parts of the text no element shows. Only the
     * line breaks between paragraphs may have no element, in a file whose elements don't take them in:
     * every other blank has one, such as the zero-width space of an empty paragraph.
     */
    misfits(pool, spans, unitsOf) {
        const isInside = position => /[\uD800-\uDBFF]/.test(pool[position - 1] || '') && /[\uDC00-\uDFFF]/.test(pool[position] || '');
        const placed = spans.filter(({ length }) => length > 0)
            .map(({ item, start, length }) => ({ item, start: unitsOf(start), end: unitsOf(start + length) }));
        const misplaced = placed.filter(({ item, start, end }) => {
            if (start < 0 || end > pool.length || isInside(start) || isInside(end)) return true;
            const { tagName, parentElement: parent } = item;
            // A line break of the paragraph's own is alone in its element, or stands at the element's end
            if (pool[start] === '\n' && end - start > 1 && parent.tagName === 'paragraph' && parent.firstElementChild === item) return true;
            if (tagName !== 'tab' && tagName !== 'image') return false;
            return pool.slice(start, end) !== (tagName === 'tab' ? '\t' : '\uFFFC');
        });
        const takeBreaks = placed.some(({ start, end }) => end - start > 1 && pool[end - 1] === '\n');
        const unseen = withoutSpans([{ start: 0, end: pool.length }], joinedSpans(placed))
            .filter(({ start, end }) => takeBreaks || /[^\n]/.test(pool.slice(start, end)));
        return misplaced.length + unseen.length;
    }

    /**
     * Give each file's lists numbers no earlier file uses: a list with the same ListId would go on
     * counting from the file before it
     */
    renumberLists(document, body, used) {
        const lists = body.flatMap(element => [element, ...Array.from(element.getElementsByTagName('paragraph'))])
            .filter(element => element.hasAttribute('ListId'));
        const renamed = new Map();
        const own = new Set(lists.map(element => element.getAttribute('ListId')));
        for (const id of own) {
            let next = id;
            for (let number = 1; used.has(next) || (next !== id && own.has(next)); number++) next = String(number);
            renamed.set(id, next);
            used.add(next);
        }
        for (const element of lists) element.setAttribute('ListId', renamed.get(element.getAttribute('ListId')));
    }

    /**
     * The styles of every file. A style named like an earlier file's but set differently is renamed,
     * along with what uses it, so no file's text takes another's look.
     * @returns {string} The <style> elements
     */
    mergeStyles(documents) {
        const serializer = new XMLSerializer();
        const signature = style => JSON.stringify(Array.from(style.attributes).filter(({ name }) => name !== 'description')
            .map(({ name, value }) => [name, value]).sort());
        const kept = new Map();
        const result = [];
        for (const document of documents) {
            const renamed = new Map();
            // The style this file's text takes when nothing names one, by its own name
            const root = document.elements.getAttribute('resolver');
            const own = document.styles && childrenNamed(document.styles, 'style').find(style => style.getAttribute('name') === root);
            const named = new Set(Array.from(document.elements.getElementsByTagName('*'))
                .flatMap(element => [element.getAttribute('resolver'), element.getAttribute('style')]));
            for (const style of document.styles ? childrenNamed(document.styles, 'style') : []) {
                const name = style.getAttribute('name') || '';
                if (!kept.has(name)) {
                    kept.set(name, signature(style));
                    result.push(serializer.serializeToString(style));
                    continue;
                }
                if (kept.get(name) === signature(style)) continue;
                // Its default is written onto the text that takes it, below, so it is kept only when named.
                // The editor's own "default" is in every file, used or not.
                if ((name === 'default' || style === own) && !named.has(name)) continue;
                let next = name;
                for (let number = 2; kept.has(next); number++) next = `${name}-${number}`;
                renamed.set(name, next);
                style.setAttribute('name', next);
                kept.set(next, signature(style));
                result.push(serializer.serializeToString(style));
            }
            for (const element of renamed.size > 0 ? Array.from(document.elements.getElementsByTagName('*')) : []) {
                for (const attribute of ['resolver', 'style']) {
                    if (renamed.has(element.getAttribute(attribute))) element.setAttribute(attribute, renamed.get(element.getAttribute(attribute)));
                }
            }
            // Once the styles and what uses them have their new names
            if (document !== documents[0]) this.keepDefaults(document, own, documents[0]);
        }
        return result.join('');
    }

    /**
     * Text that names no font or size takes the document's default style. When this file's default
     * differs from the one kept, write its formatting onto that text, unless the text, what holds
     * it (its paragraph) or a style either names sets its own. A default style that gives no font or
     * size leaves it to the editor, so what the editor most likely shows is written, and reported.
     */
    keepDefaults(document, style, first) {
        const stylesOf = ({ styles }) => (styles ? childrenNamed(styles, 'style') : []);
        const base = stylesOf(first)
            .find(other => other.getAttribute('name') === first.elements.getAttribute('resolver'));
        const styles = new Map(stylesOf(document).map(other => [other.getAttribute('name'), other]));
        const isSet = (run, attribute) => {
            for (let element = run; element && element !== document.elements; element = element.parentElement) {
                const named = ['resolver', 'style'].map(name => styles.get(element.getAttribute(name)));
                if ([element, ...named].some(holder => holder && holder.hasAttribute(attribute))) return true;
            }
            return false;
        };
        const runs = this.partsOf(document).body.flatMap(element => [element, ...Array.from(element.getElementsByTagName('*'))])
            .filter(({ tagName }) => ['content', 'tab', 'space', 'field'].includes(tagName));
        for (const attribute of TEXT_ATTRIBUTES) {
            // Text that isn't bold, or has no color, has to say so under a default that is or does
            const inherited = base && base.getAttribute(attribute);
            const plain = inherited === 'true' ? 'false' : (inherited && PLAIN_COLORS[attribute]);
            const own = (style && style.getAttribute(attribute)) || plain;
            // Without a font of its own it would take the first file's
            const assumed = !own && DEFAULT_FONT[attribute] && this.fontOf(document, attribute);
            const value = own || assumed;
            if (!value || (inherited || (assumed && this.fontOf(first, attribute))) === value) continue;
            for (const run of runs) {
                if (isSet(run, attribute)) continue;
                run.setAttribute(attribute, value);
                if (assumed) this.addFinding('mergeDefaultFont', document);
            }
        }
    }

    /** The family or size of text no style gives one: that of the style called "default", or the format's own */
    fontOf(document, attribute) {
        if (!DEFAULT_FONT[attribute]) return null;
        return (document.plainStyle && document.plainStyle.getAttribute(attribute)) || DEFAULT_FONT[attribute];
    }

    /** A file's <pageFormat>, with the format's defaults for what it leaves out */
    pageFormatOf({ properties }) {
        const [element] = properties ? childrenNamed(properties, 'pageFormat') : [];
        return Object.fromEntries(Object.entries(PAGE_FORMAT_DEFAULTS)
            .map(([name, value]) => [name, (element && element.getAttribute(name)) || value]));
    }

    /**
     * The room a file's page has for its text, in points
     * @returns {{width: number, height: number, paperEdge: number}|null} paperEdge: where the paper ends, from
     *   the left edge of the text. null when the paper isn't A4, the only one the format documents.
     */
    textArea(document) {
        const format = this.pageFormatOf(document);
        if (format.mediaSizeName !== '1') return null;
        const [left, right, top, bottom] = ['leftMargin', 'rightMargin', 'topMargin', 'bottomMargin'].map(name => Number(format[name]));
        const [short, long] = A4_POINTS;
        const [paperWidth, paperHeight] = Number(format.paperOrientation) === 0 ? [long, short] : [short, long];
        const area = { width: paperWidth - left - right, height: paperHeight - top - bottom, paperEdge: paperWidth - left };
        return area.width > 0 && area.height > 0 ? area : null;
    }

    /**
     * Bring what a file laid out on a wider or higher page than the first file's to that page, as a
     * conversion does with a landscape section after a portrait one, so that nothing stands past the
     * edge of the paper. What fits there stays as it is.
     */
    fitToPage(document, first) {
        const [own, page] = [document, first].map(file => this.textArea(file));
        if (!own || !page) return;
        const isNarrower = own.width > page.width + FIT_TOLERANCE;
        const isLower = own.height > page.height + FIT_TOLERANCE;
        if (!isNarrower && !isLower) return;
        const isFitted = this.fitWidth(document, this.partsOf(document).body, isNarrower ? own : null,
            { width: isNarrower ? page.width : Infinity, height: isLower ? page.height - PICTURE_LINE_ROOM : Infinity });
        if (isFitted) this.addFinding('mergeFitted', document);
    }

    /**
     * Fit elements into narrower lines
     * @param {Object} document - See read
     * @param {Array<Element>} elements - The body's, or a cell's
     * @param {{width: number, paperEdge?: number}|null} own - The lines they were laid out in; null when
     *   those aren't wider, or when it isn't known
     * @param {{width: number, height: number}} room - What they have now
     * @returns {boolean} Whether anything had to change
     */
    fitWidth(document, elements, own, room) {
        // A page break holds a paragraph of its own
        const blocks = elements.flatMap(element => (element.tagName === 'page-break' ? childrenNamed(element) : [element]));
        const paragraphs = blocks.filter(({ tagName }) => tagName === 'paragraph');
        let isFitted = own !== null && this.fitLayouts(document, paragraphs, own, room.width);
        for (const paragraph of paragraphs) {
            const indent = name => Number(paragraph.getAttribute(name)) || 0;
            const width = Math.max(room.width - indent('LeftIndent') - indent('RightIndent') - Math.max(indent('FirstLineIndent'), 0),
                Math.min(room.width, LEAST_LINE));
            for (const image of Array.from(paragraph.getElementsByTagName('image'))) {
                const [imageWidth, imageHeight] = ['width', 'height'].map(name => Number(image.getAttribute(name)));
                if (!(imageWidth > 0 && imageHeight > 0) || (imageWidth <= width + FIT_TOLERANCE && imageHeight <= room.height + FIT_TOLERANCE)) continue;
                const scale = Math.min(width / imageWidth, room.height / imageHeight);
                // The picture of a thin line isn't made thinner than a point, or it could disappear
                const scaled = size => String(Math.max(Math.min(size, 1), Math.floor(size * scale * 10) / 10));
                image.setAttribute('width', scaled(imageWidth));
                image.setAttribute('height', scaled(imageHeight));
                isFitted = true;
            }
        }
        for (const table of blocks.filter(({ tagName }) => tagName === 'table')) {
            const given = (table.getAttribute('columnSpans') || '').split(',');
            // One without a width that can be read stays as it is written
            const spans = given.map(span => (Number(span) > 0 ? Number(span) : 0));
            const total = spans.reduce((sum, span) => sum + span, 0);
            const isWider = Number.isFinite(total) && total > room.width + FIT_TOLERANCE;
            const widths = spans.map(span => (isWider && span > 0 ? Math.max(1, Math.round(span * room.width / total)) : span));
            if (isWider) {
                table.setAttribute('columnSpans', widths.map((width, i) => (spans[i] > 0 ? width : given[i])).join(','));
                isFitted = true;
            }
            for (const row of childrenNamed(table, 'row')) {
                let next = 0;
                for (const cell of childrenNamed(row, 'cell')) {
                    const column = next;
                    const end = column + Math.max(1, Number.parseInt(cell.getAttribute('colspan'), 10) || 1);
                    next = end;
                    const inCell = columns => Math.max(1, columns.slice(column, end).reduce((sum, span) => sum + span, 0) - CELL_SIDE_MARGINS);
                    // Widths that weren't changed may be shares, as older conversions wrote them: the page's room is what is sure
                    const isKnown = isWider && end <= spans.length;
                    if (this.fitWidth(document, childrenNamed(cell), isKnown ? { width: inCell(spans) } : null,
                        isKnown ? { ...room, width: inCell(widths) } : room)) isFitted = true;
                }
            }
        }
        return isFitted;
    }

    /**
     * Scale the indents and tab stops of paragraphs that were laid out in wider lines, by the same rule as
     * a conversion (see layoutsToScale)
     * @returns {boolean} Whether any had to be
     */
    fitLayouts(document, paragraphs, own, width) {
        const layouts = paragraphs.map(paragraph => {
            const value = name => Number(paragraph.getAttribute(name)) || 0;
            const layout = { leftIndent: value('LeftIndent'), rightIndent: value('RightIndent'), firstLineIndent: value('FirstLineIndent') };
            const stops = (paragraph.getAttribute('TabSet') || '').split(',').filter(Boolean).map(stop => {
                const [position, alignment = '0', leader = '0'] = stop.split(':');
                return { position: Number(position), alignment, leader };
            }).filter(({ position }) => Number.isFinite(position)).sort((a, b) => a.position - b.position);
            return { paragraph, stops, ...layout, tabStops: this.stopsInUse(document, paragraph, layout, stops, own.width), runs: [{ type: 'tab' }] };
        });
        const scaled = layoutsToScale(layouts, own.width, own.paperEdge ?? Infinity, width);
        const written = value => (Number.isInteger(value) ? value.toFixed(1) : String(value));
        for (const { paragraph, stops, leftIndent, rightIndent, firstLineIndent } of scaled) {
            const layout = { leftIndent, rightIndent, firstLineIndent, tabStops: stops };
            scaleLayout(layout, width / own.width);
            for (const [name, value] of [['LeftIndent', layout.leftIndent], ['RightIndent', layout.rightIndent], ['FirstLineIndent', layout.firstLineIndent]]) {
                if (paragraph.hasAttribute(name)) paragraph.setAttribute(name, written(value));
            }
            if (stops.length > 0) {
                paragraph.setAttribute('TabSet', stopsBeforeEdge(layout.tabStops, width, layout.rightIndent)
                    .map(({ position, alignment, leader }) => `${position.toFixed(1)}:${alignment}:${leader}`).join(','));
            }
        }
        return scaled.length > 0;
    }

    /**
     * The tab stops a paragraph's tabs lead to, going by its letters' estimated widths. A conversion writes
     * Word's default stops up to the edge of the page, and most of them hold nothing.
     * @returns {Array<Object>} Some of the stops
     */
    stopsInUse(document, paragraph, { leftIndent, rightIndent, firstLineIndent }, stops, width) {
        const used = [];
        if (stops.length === 0) return used;
        let at = leftIndent + firstLineIndent;
        const goOn = distance => {
            at += distance;
            const line = Math.max(width - rightIndent - leftIndent, LEAST_LINE);
            if (at > width - rightIndent) at = leftIndent + (at - leftIndent) % line;
        };
        for (const item of Array.from(paragraph.children)) {
            if (item.tagName === 'image') { goOn(Number(item.getAttribute('width')) || 0); continue; }
            const start = Number(item.getAttribute('startOffset')) || 0;
            const text = document.pool.slice(start, start + (Number(item.getAttribute('length')) || 0));
            for (const part of text.split(/([\t\n])/)) {
                if (part === '\n') at = leftIndent;
                else if (part === '\t') {
                    const stop = stops.find(({ position }) => position > at);
                    if (!stop) continue;
                    used.push(stop);
                    at = stop.position;
                } else if (part !== '') {
                    goOn(estimatedWidth({
                        type: 'text', text: part, fontFamily: item.getAttribute('family') || undefined,
                        fontSize: Number(item.getAttribute('size')) || undefined, bold: item.getAttribute('bold') === 'true'
                    }).most);
                }
            }
        }
        return used;
    }

    /** Report what the merged document doesn't keep of each file */
    reportLosses(documents) {
        const [first] = documents;
        const propertyOf = (document, name) => (document.properties && childrenNamed(document.properties, name)[0]) || null;
        const valueOf = (element, name) => (element && element.getAttribute(name)) || '';
        const formatOf = document => Object.values(this.pageFormatOf(document));
        const isSame = (a, b) => a === b || Math.abs(Number(a) - Number(b)) <= PAGE_FORMAT_TOLERANCE;
        const areSame = (a, b) => a.every((value, i) => isSame(value, b[i]));
        // The picture and its place; one without a picture shows nothing, wherever it would go
        const backgroundOf = document => {
            const element = propertyOf(document, 'bgImage');
            const picture = ['bgImageData', 'bgImageSource'].map(name => valueOf(element, name).trim());
            return [JSON.stringify(picture), ...BACKGROUND_MARGINS.map(name => (picture.join('') === '' ? '' : valueOf(element, name)))];
        };
        const edgesOf = document => {
            const { headers, footers } = this.partsOf(document);
            return JSON.stringify([headers, footers].map(elements => this.lookOf(document, elements)));
        };
        const [format, background, edges] = [formatOf(first), backgroundOf(first), edgesOf(first)];

        for (const document of documents) {
            if (document.signed) this.addFinding('mergeSignatures', document);
            if (document.otherParts.length > 0 ||
                childrenNamed(document.template).some(child => !['content', 'properties', 'elements', 'styles', 'webID'].includes(child.tagName) &&
                    (child.textContent.trim() !== '' || child.children.length > 0 || child.attributes.length > 0))) {
                this.addFinding('mergeParts', document);
            }
            // Characters outside the first Unicode plane count as one in some editors' offsets and as two in others'
            if (/[\uD800-\uDBFF][\uDC00-\uDFFF]/.test(document.pool)) this.addFinding('mergeOffsets', document);
            if (this.hasUnshownText(document)) this.addFinding('mergeUnshownText', document);
            if (document === first) continue;
            if (!areSame(formatOf(document), format)) this.addFinding('mergePageSetup', document);
            if (!areSame(backgroundOf(document), background)) this.addFinding('mergeBackground', document);
            if (edgesOf(document) !== edges) this.addFinding('mergeHeaders', document);
        }
    }

    /**
     * How a file's headers or footers look, to compare with another file's: their text, pictures and
     * page number, with every value that changes the look, whichever way the file sets it. Text cut
     * into runs differently, a value left out or written as its default, and names look the same.
     * @param {Object} document - See read
     * @param {Array<Element>} edges - Its headers, or its footers
     * @returns {Array} Empty when they show nothing, as when there are none
     */
    lookOf(document, edges) {
        const styles = new Map((document.styles ? childrenNamed(document.styles, 'style') : []).map(style => [style.getAttribute('name'), style]));
        const root = styles.get(document.elements.getAttribute('resolver'));
        const isPlain = (name, value) => value === '' || value === 'false' || Number(value) === 0 ||
            value === (name === 'pageNumber-color' ? PLAIN_COLORS.foreground : PLAIN_COLORS[name]);
        // An element's values by name, over those of the styles it names
        const valuesOf = element => {
            const values = {};
            const named = ['resolver', 'style'].map(name => styles.get(element.getAttribute(name))).filter(Boolean);
            for (const holder of [...named.reverse(), element]) {
                for (const { name, value } of Array.from(holder.attributes)) if (!UNSEEN_ATTRIBUTES.has(name)) values[name] = value;
            }
            return values;
        };
        // In one order and spelling, so 12 and 12.0 are the same
        const listed = values => Object.entries(values).filter(([name, value]) => !isPlain(name, value))
            .map(([name, value]) => `${name}=${Number.isFinite(Number(value)) ? Number(value) : value}`).sort();
        let shows = false;

        const describe = (element, inherited) => {
            const values = valuesOf(element);
            const text = { ...inherited };
            const other = {};
            for (const [name, value] of Object.entries(values)) (TEXT_ATTRIBUTES.includes(name) ? text : other)[name] = value;
            if (!['header', 'footer', 'paragraph', 'content', 'tab', 'space'].includes(element.tagName) ||
                Object.entries(other).some(([name, value]) => name.startsWith('pageNumber-') && value !== '')) shows = true;

            const parts = [];
            for (const child of childrenNamed(element)) {
                if (!['content', 'tab', 'space'].includes(child.tagName)) {
                    parts.push(describe(child, text));
                    continue;
                }
                const [{ start, length } = { start: 0, length: 0 }] = this.addressed(child);
                const words = document.pool.slice(start, start + length).replace(/\u200B/g, '').replace(/[^\S\t]+/g, ' ');
                const last = parts[parts.length - 1];
                const look = listed({ ...text, ...valuesOf(child) }).join(' ');
                if (words.trim() !== '') shows = true;
                // A blank has no look of its own beside other text
                const isBlank = words.trim() === '' && !words.includes('\t');
                if (isBlank && !last) continue;
                if (last && last.look !== undefined && (last.look === look || isBlank)) last.words += words;
                else if (words !== '') parts.push({ look, words });
            }
            const lastRun = parts[parts.length - 1];
            if (lastRun && lastRun.look !== undefined) {
                lastRun.words = lastRun.words.trimEnd();
                if (lastRun.words === '') parts.pop();
            }
            const own = this.addressed(element).filter(({ item }) => item === element)
                .map(({ start, length }) => document.pool.slice(start, start + length));
            return [element.tagName, listed(other), own, parts];
        };
        const base = {};
        for (const name of TEXT_ATTRIBUTES) base[name] = (root && root.getAttribute(name)) || this.fontOf(document, name) || '';
        const looks = edges.map(edge => describe(edge, base));
        return shows ? looks : [];
    }
}
