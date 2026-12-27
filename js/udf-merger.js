/**
 * UDF Merger Module
 * Joins several .udf files into one. The files are merged as they are, element by element, so what
 * the UYAP editor wrote into them stays: nothing is converted or rebuilt.
 *
 * A UDF keeps all its text in one pool (<content>), header first, then the body, then the footer,
 * and every element points at its part of the pool with startOffset and length. Merging puts the
 * pools one after another and moves each file's offsets along by what comes before it.
 *
 * A UDF has one page setup, one header and one footer. The first file's are kept for the whole
 * document, and what the other files had is reported.
 */

// What a merge failure is called in the console; app strings have the message for each code
const MERGE_FAILURES = {
    notUdf: 'Not a UDF: no content.xml with a <template>',
    damaged: 'The UDF is damaged: its content.xml cannot be read',
    tooLarge: 'The UDF is too large to merge in the browser'
};

// The notes a merge can have, in the order they are listed
const MERGE_FINDING_CODES = ['mergeSignatures', 'mergeHeaders', 'mergeOffsets', 'mergeParts', 'mergePageSetup', 'mergeBackground'];

// Where a <bgImage> leaves the page free; "Rigt" is the format's own spelling
const BACKGROUND_MARGINS = ['bgImageLeftMargin', 'bgImageRigtMargin', 'bgImageUpMargin', 'bgImageBottomMargin'];

// The <pageFormat> attributes that lay out the page
const PAGE_FORMAT_ATTRIBUTES = ['mediaSizeName', 'leftMargin', 'rightMargin', 'topMargin', 'bottomMargin', 'paperOrientation',
    'headerFOffset', 'footerFOffset'];
// The attributes that format text, on a <style> or on the text itself
const TEXT_ATTRIBUTES = ['family', 'size', 'bold', 'italic', 'underline', 'strikethrough', 'superscript', 'subscript', 'foreground', 'background'];
// What the editor shows where no color is given: black on white
const PLAIN_COLORS = { foreground: '-16777216', background: '-1' };
// How far two margins may differ and still be the same, in points
const PAGE_FORMAT_TOLERANCE = 0.5;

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
        const documents = [];
        for (const [index, file] of files.entries()) documents.push(await this.read(file, index));

        const xml = this.mergeDocuments(documents, pageBreaks);
        const zip = new JSZip();
        zip.file('content.xml', xml);
        const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
        const findings = MERGE_FINDING_CODES.filter(code => this.findings.has(code))
            .map(code => ({ code, files: this.findings.get(code) }));
        return { blob, xml, findings };
    }

    /** Record that a file had something the merged document doesn't keep, once per file */
    addFinding(code, document) {
        if (!this.findings.has(code)) this.findings.set(code, []);
        const files = this.findings.get(code);
        if (!files.includes(document.name)) files.push(document.name);
    }

    /**
     * Read a file's content.xml: from the ZIP a UDF is, or the bare XML some programs save as .udf
     * @param {Blob} file
     * @param {number} index - Its place in the merge
     * @returns {Promise<Object>} { name, index, xml, template, pool, elements, properties, styles }
     */
    async read(file, index) {
        const { name } = file;
        const buffer = typeof file.arrayBuffer === 'function' ? await file.arrayBuffer() : file;
        const bytes = new Uint8Array(buffer.buffer || buffer, buffer.byteOffset || 0, buffer.byteLength);
        const document = { name, index, otherParts: [] };

        let text;
        if (bytes[0] === 0x50 && bytes[1] === 0x4B) {
            text = await this.readZip(buffer, document);
        } else {
            if (bytes.length > MAX_PART_BYTES) throw mergeFailure('tooLarge', name);
            text = decodeXmlPart(bytes);
            if (!/^\uFEFF?\s*</.test(text)) throw mergeFailure('notUdf', name);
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
        return Object.assign(document, {
            xml, template, pool: content.textContent, elements,
            properties: childrenNamed(template, 'properties')[0] || null,
            styles: childrenNamed(template, 'styles')[0] || null
        });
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
        try {
            return decodeXmlPart(await inflatePart(part, MAX_PART_BYTES, declared));
        } catch (error) {
            throw mergeFailure(error && error.code === 'tooLarge' ? 'tooLarge' : 'damaged', name);
        }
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
        let pool = '';

        for (const document of documents) {
            const { header, body, textStart, textEnd } = this.partsOf(document);
            this.renumberLists(document, body, listIds);
            if (document === first) {
                // The first file's header and body stay where they are
                if (header) written.push(serializer.serializeToString(header));
                pool = document.pool.slice(0, textEnd);
            } else {
                // One file's last paragraph and the next one's first are separate paragraphs
                if (pool !== '' && !pool.endsWith('\n')) pool += '\n';
                this.moveOffsets(body, pool.length - textStart);
                pool += document.pool.slice(textStart, textEnd);
                const previous = this.partsOf(documents[document.index - 1]).body;
                const isBroken = [previous[previous.length - 1], body[0]].some(element => element && element.tagName === 'page-break');
                if (pageBreaks && body.length > 0 && !isBroken) written.push('<page-break />');
            }
            written.push(...body.map(element => serializer.serializeToString(element)));
        }

        // The first file's footer comes after every body, and its text at the end of the pool
        const { footer, footerText, textEnd } = this.partsOf(first);
        if (footer) {
            if (footerText !== '') {
                if (!pool.endsWith('\n')) pool += '\n';
                this.moveOffsets([footer], pool.length - textEnd);
                pool += footerText;
            }
            written.push(serializer.serializeToString(footer));
        }
        return this.write(documents, pool, written, styles);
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
     * @returns {Object} header and footer (elements or null) and body (the elements between);
     *   textStart and textEnd: the part of the pool that is the body's; footerText: the footer's,
     *   from textEnd on. A header's or footer's text is cut off only where the format puts it, before
     *   or after everything the body points at; anywhere else it stays in the pool, unused.
     */
    partsOf(document) {
        if (document.parts) return document.parts;
        const children = childrenNamed(document.elements);
        const header = children.find(element => element.tagName === 'header') || null;
        const footer = children.find(element => element.tagName === 'footer') || null;
        const body = children.filter(element => element !== header && element !== footer);
        const spanOf = elements => {
            const spans = elements.flatMap(element => this.addressed(element));
            return spans.length === 0 ? null : {
                start: Math.min(...spans.map(({ start }) => start)), end: Math.max(...spans.map(({ start, length }) => start + length))
            };
        };
        const size = document.pool.length;
        const headerSpan = header && spanOf([header]);
        const footerSpan = footer && spanOf([footer]);
        const bodySpan = spanOf(body) || { start: headerSpan ? headerSpan.end : 0, end: headerSpan ? headerSpan.end : 0 };
        const textStart = headerSpan && headerSpan.end <= bodySpan.start ? bodySpan.start : 0;
        const textEnd = footerSpan && footerSpan.start >= bodySpan.end ? footerSpan.start : size;
        document.parts = { header, footer, body, textStart, textEnd, footerText: document.pool.slice(textEnd) };
        return document.parts;
    }

    /** The elements, from this one down, that point at the pool */
    addressed(element) {
        const all = element.hasAttribute('startOffset') ? [element] : [];
        all.push(...Array.from(element.getElementsByTagName('*')).filter(child => child.hasAttribute('startOffset')));
        return all.map(item => ({
            item, start: Number.parseInt(item.getAttribute('startOffset'), 10) || 0, length: Number.parseInt(item.getAttribute('length'), 10) || 0
        }));
    }

    /** Move what elements point at along the pool */
    moveOffsets(elements, distance) {
        for (const element of elements) {
            for (const { item, start } of this.addressed(element)) item.setAttribute('startOffset', String(start + distance));
        }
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
     * it (its paragraph) or a style either names sets its own.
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
        for (const attribute of TEXT_ATTRIBUTES) {
            // Text that isn't bold, or has no color, has to say so under a default that is or does
            const inherited = base && base.getAttribute(attribute);
            const plain = inherited === 'true' ? 'false' : (inherited && PLAIN_COLORS[attribute]);
            const value = (style && style.getAttribute(attribute)) || plain;
            if (!value || (base && base.getAttribute(attribute) === value)) continue;
            for (const name of ['content', 'tab', 'space', 'field']) {
                for (const run of Array.from(document.elements.getElementsByTagName(name))) {
                    if (!isSet(run, attribute)) run.setAttribute(attribute, value);
                }
            }
        }
    }

    /** Report what the merged document doesn't keep of each file */
    reportLosses(documents) {
        const [first] = documents;
        const formatOf = document => {
            const element = document.properties && childrenNamed(document.properties, 'pageFormat')[0];
            return PAGE_FORMAT_ATTRIBUTES.map(name => (element && element.getAttribute(name)) || '');
        };
        const isSame = (a, b) => a === b || Math.abs(Number(a) - Number(b)) <= PAGE_FORMAT_TOLERANCE;
        const backgroundOf = document => {
            const element = document.properties && childrenNamed(document.properties, 'bgImage')[0];
            const data = (element && element.getAttribute('bgImageData')) || '';
            // The same picture elsewhere on the page is another background
            return data && [data, ...BACKGROUND_MARGINS.map(name => Math.round(Number(element.getAttribute(name)) || 0))].join('|');
        };
        const edgeOf = (document, edge) => {
            const element = this.partsOf(document)[edge];
            if (!element) return '';
            const words = this.addressed(element).map(({ start, length }) => document.pool.slice(start, start + length)).join('');
            const pictures = Array.from(element.getElementsByTagName('image')).map(image => image.getAttribute('imageData'));
            // A page number the editor draws is no text of the file's
            const number = element.hasAttribute('pageNumber-spec') ? ['#'] : [];
            return [words.replace(/[\s\u200B]+/g, ' ').trim(), ...pictures, ...number].join('|');
        };

        for (const document of documents) {
            if (document.signed) this.addFinding('mergeSignatures', document);
            if (document.otherParts.length > 0 ||
                childrenNamed(document.template).some(child => !['content', 'properties', 'elements', 'styles', 'webID'].includes(child.tagName) &&
                    (child.textContent.trim() !== '' || child.children.length > 0))) {
                this.addFinding('mergeParts', document);
            }
            // Characters outside the first Unicode plane count as one in some editors' offsets and as two in others'
            if (/[\uD800-\uDBFF][\uDC00-\uDFFF]/.test(document.pool)) this.addFinding('mergeOffsets', document);
            if (document === first) continue;
            const format = formatOf(first);
            if (formatOf(document).some((value, i) => !isSame(value, format[i]))) this.addFinding('mergePageSetup', document);
            if (backgroundOf(document) !== backgroundOf(first)) this.addFinding('mergeBackground', document);
            if (edgeOf(document, 'header') !== edgeOf(first, 'header') || edgeOf(document, 'footer') !== edgeOf(first, 'footer')) {
                this.addFinding('mergeHeaders', document);
            }
        }
    }
}
