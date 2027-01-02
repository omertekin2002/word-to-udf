/**
 * Test helpers: load the browser scripts into a node:vm context, build
 * minimal .docx files in memory, and run the full parser -> generator pipeline.
 */

const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const JSZip = require('jszip');
const { JSDOM } = require('jsdom');

const ROOT = path.resolve(__dirname, '..', '..');
const SCRIPTS = ['js/utils.js', 'js/docx-parser.js', 'js/pdf-file.js', 'js/pdf-reader.js', 'js/pdf-graphics.js', 'js/pdf-tables.js', 'js/pdf-columns.js', 'js/pdf-parser.js', 'js/udf-generator.js', 'js/udf-merger.js', 'js/editor-checks.js'];
const { DOMParser, XMLSerializer } = new JSDOM('').window;

/**
 * Load the site's scripts, unmodified, the way the page's <script> tags do.
 * @returns {{DocxParser: Function, PdfParser: Function, PdfFile: Function, UdfGenerator: Function, UdfMerger: Function, parseXml: Function, editorChecks: Function, EDITOR_CHECKS: Array, MAX_EDITOR_CHECKS: number, equationFieldText: Function}}
 */
function loadConverter() {
    const context = vm.createContext({ DOMParser, XMLSerializer, JSZip, TextDecoder, atob, btoa, console, setTimeout, URL, DecompressionStream, CompressionStream });
    for (const file of SCRIPTS) {
        const code = fs.readFileSync(path.join(ROOT, file), 'utf8');
        vm.runInContext(code, context, { filename: file });
    }
    // Top-level class declarations live in the shared script scope, not on the global object
    return vm.runInContext('({ DocxParser, PdfParser, PdfFile, UdfGenerator, UdfMerger, parseXml, editorChecks, EDITOR_CHECKS, MAX_EDITOR_CHECKS, equationFieldText, recolorPixels, UnseenWords })', context);
}

const NAMESPACES = [
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
    'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
    'xmlns:v="urn:schemas-microsoft-com:vml"',
    'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
].join(' ');

const RELATIONSHIP_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const WORDML_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
const MEDIA_CONTENT_TYPES = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp' };
const CHUNK_CONTENT_TYPES = { mht: 'message/rfc822', html: 'text/html', htm: 'text/html', rtf: 'application/rtf' };

/**
 * Build a minimal .docx in memory. Optional parts get the content-type override and
 * document relationship a Word-saved file gives them.
 * @param {string} bodyXml - Contents of <w:body>
 * @param {Object} [options]
 * @param {Object<string,string>} [options.footnotes] - Footnote id -> inner XML (paragraphs)
 * @param {Object<string,string>} [options.endnotes] - Endnote id -> inner XML (paragraphs)
 * @param {Object<string,string>} [options.footnoteRels] - Image relationships of the footnotes part, in
 *   word/_rels/footnotes.xml.rels: id -> target relative to the part, e.g. { rIdNotePic: 'media/note.png' }
 * @param {Object<string,string>} [options.endnoteRels] - The same for the endnotes part
 * @param {Object<string,Buffer>} [options.media] - File name under word/media/ -> bytes. Each gets
 *   a document relationship with id `rId_<name without extension>`, e.g. image1.png -> rId_image1
 * @param {string} [options.styles] - Contents of <w:styles> in word/styles.xml
 * @param {string} [options.numbering] - Contents of <w:numbering> in word/numbering.xml
 * @param {string} [options.background] - A <w:background>, before the body
 * @param {string} [options.sectPr] - Contents of the body's final <w:sectPr>, e.g. a <w:endnotePr>
 * @param {string} [options.settings] - Contents of <w:settings> in word/settings.xml, e.g. a <w:endnotePr>
 * @param {Object<string,string>} [options.chunks] - File name under word/ -> contents of an embedded chunk
 *   (w:altChunk). Each gets an aFChunk relationship with id `rId_<name without extension>`, e.g.
 *   afchunk.mht -> rId_afchunk
 * @param {Array<{name: string, root: string, type: string, id: string, inner: string, rels?: Object<string,string>}>} [options.parts] - More
 *   parts under word/, e.g. { name: 'header1.xml', root: 'hdr', type: 'header', id: 'rIdHeader1', inner: '<w:p>...</w:p>' }:
 *   `inner` goes in the <w:{root}> root, `type` names both the relationship and the content type. `rels` gives
 *   the part its own image relationships, in word/_rels/<name>.rels: id -> target relative to the part,
 *   e.g. { rIdLogo: 'media/logo.png' }
 * @param {{major?: string, minor?: string}|string} [options.theme] - A theme part, word/theme/theme1.xml, whose
 *   font scheme gives these major and minor Latin typefaces (an omitted one has no a:latin), or a string
 *   that is the whole part as it is
 * @param {Object<string,Buffer>} [options.files] - More package parts, path -> bytes, with no relationship, e.g.
 *   { 'word/media/logo.png': PNG } for a picture only a header relates to
 * @param {Object<string,Array<string>>} [options.relationships] - More document relationships, id -> [type, target], e.g.
 *   { rIdStore: ['customXml', '../customXml/item1.xml'] } for a custom XML part given in options.files
 * @param {Object<string,Object<string,string>>} [options.links] - External hyperlink relationships
 *   (TargetMode="External"), by the name under word/ of the part they belong to, then id -> address, e.g.
 *   { 'document.xml': { rIdLink1: 'https://example.org/karar' }, 'footnotes.xml': { rIdNoteLink: '...' } }
 * @returns {Promise<Buffer>}
 */
async function buildDocx(bodyXml, options = {}) {
    const parts = [];
    const defaults = [];
    const overrides = [];
    const rels = [];
    const links = options.links || {};
    const linkRels = name => Object.entries(links[name] || {}).map(([relId, address]) =>
        `<Relationship Id="${relId}" Type="${RELATIONSHIP_TYPE}hyperlink" Target="${address}" TargetMode="External"/>`);
    const wordPart = (name, rootTag, inner, type = rootTag, id = `rId_${rootTag}`, partRels = null) => {
        parts.push([`word/${name}`,
            `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${rootTag} ${NAMESPACES}>${inner}</w:${rootTag}>`]);
        overrides.push(`<Override PartName="/word/${name}" ContentType="${WORDML_CONTENT_TYPE}${type}+xml"/>`);
        rels.push(`<Relationship Id="${id}" Type="${RELATIONSHIP_TYPE}${type}" Target="${name}"/>`);
        const own = [
            ...Object.entries(partRels || {}).map(([relId, target]) =>
                `<Relationship Id="${relId}" Type="${RELATIONSHIP_TYPE}image" Target="${target}"/>`),
            ...linkRels(name)
        ];
        if (own.length > 0) {
            parts.push([`word/_rels/${name}.rels`,
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                own.join('') + '</Relationships>']);
        }
    };

    const sectPr = options.sectPr === undefined ? '' : `<w:sectPr>${options.sectPr}</w:sectPr>`;
    parts.push(['word/document.xml',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NAMESPACES}>${options.background || ''}<w:body>${bodyXml}${sectPr}</w:body></w:document>`]);

    if (options.styles !== undefined) wordPart('styles.xml', 'styles', options.styles);
    if (options.numbering !== undefined) wordPart('numbering.xml', 'numbering', options.numbering);
    if (options.settings !== undefined) wordPart('settings.xml', 'settings', options.settings);
    for (const { name, root, type, id, inner, rels: partRels } of options.parts || []) wordPart(name, root, inner, type, id, partRels);
    if (options.theme !== undefined) {
        parts.push(['word/theme/theme1.xml', typeof options.theme === 'string' ? options.theme : themePart(options.theme)]);
        overrides.push('<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>');
        rels.push(`<Relationship Id="rId_theme" Type="${RELATIONSHIP_TYPE}theme" Target="theme/theme1.xml"/>`);
    }

    // Notes parts start with Word's separator and continuation separator notes
    for (const type of ['footnote', 'endnote']) {
        if (!options[`${type}s`]) continue;
        const notes = Object.entries(options[`${type}s`])
            .map(([id, inner]) => `<w:${type} w:id="${id}">${inner}</w:${type}>`)
            .join('');
        wordPart(`${type}s.xml`, `${type}s`,
            `<w:${type} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${type}>` +
            `<w:${type} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${type}>` +
            notes, `${type}s`, `rId_${type}s`, options[`${type}Rels`]);
    }

    if (options.media) {
        for (const [name, data] of Object.entries(options.media)) {
            parts.push([`word/media/${name}`, data]);
            rels.push(`<Relationship Id="rId_${name.replace(/\.[^.]*$/, '')}" ` +
                `Type="${RELATIONSHIP_TYPE}image" Target="media/${name}"/>`);
            const extension = name.split('.').pop().toLowerCase();
            const entry = `<Default Extension="${extension}" ` +
                `ContentType="${MEDIA_CONTENT_TYPES[extension] || 'application/octet-stream'}"/>`;
            if (!defaults.includes(entry)) defaults.push(entry);
        }
    }

    for (const [name, data] of Object.entries(options.files || {})) {
        parts.push([name, data]);
        const extension = name.split('.').pop().toLowerCase();
        const entry = `<Default Extension="${extension}" ContentType="${MEDIA_CONTENT_TYPES[extension] || 'application/octet-stream'}"/>`;
        if (!defaults.includes(entry)) defaults.push(entry);
    }

    for (const [name, data] of Object.entries(options.chunks || {})) {
        parts.push([`word/${name}`, data]);
        rels.push(`<Relationship Id="rId_${name.replace(/\.[^.]*$/, '')}" Type="${RELATIONSHIP_TYPE}aFChunk" Target="${name}"/>`);
        const extension = name.split('.').pop().toLowerCase();
        const entry = `<Default Extension="${extension}" ContentType="${CHUNK_CONTENT_TYPES[extension] || 'application/octet-stream'}"/>`;
        if (!defaults.includes(entry)) defaults.push(entry);
    }

    for (const [id, [type, target]] of Object.entries(options.relationships || {})) {
        rels.push(`<Relationship Id="${id}" Type="${RELATIONSHIP_TYPE}${type}" Target="${target}"/>`);
    }
    rels.push(...linkRels('document.xml'));
    if (rels.length > 0) {
        parts.push(['word/_rels/document.xml.rels',
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`]);
    }

    // Package parts first, the way Word orders the archive
    const zip = new JSZip();
    zip.file('[Content_Types].xml',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        defaults.join('') +
        `<Override PartName="/word/document.xml" ContentType="${WORDML_CONTENT_TYPE}document.main+xml"/>` +
        overrides.join('') +
        '</Types>');
    zip.file('_rels/.rels',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rId1" Type="${RELATIONSHIP_TYPE}officeDocument" Target="word/document.xml"/>` +
        '</Relationships>');
    for (const [name, data] of parts) zip.file(name, data);

    return zip.generateAsync({ type: 'nodebuffer' });
}

/**
 * A theme part (a:theme) whose font scheme gives these Latin typefaces
 * @param {{major?: string, minor?: string}} fonts - An omitted one has no a:latin
 * @returns {string}
 */
function themePart({ major, minor }) {
    const font = (slot, typeface) => `<a:${slot}Font>` +
        (typeface === undefined ? '' : `<a:latin typeface="${typeface}" panose="020F0302020204030204"/>`) +
        '<a:ea typeface=""/><a:cs typeface=""/>' + `</a:${slot}Font>`;
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements>' +
        '<a:fontScheme name="Office">' + font('major', major) + font('minor', minor) + '</a:fontScheme>' +
        '</a:themeElements></a:theme>';
}

/**
 * Build a minimal OLE compound file (MS-CFB, version 3): the header, the directory sectors,
 * then one FAT sector chaining them. The root storage holds `children`, each a stream name
 * or a storage `{ name, children }`; siblings are linked through their right sibling IDs.
 * @param {Array<string|{name: string, children: Array}>} children
 * @param {Object} [options]
 * @param {Buffer} [options.trailer] - Bytes after the FAT sector, outside any chain
 * @returns {Buffer}
 */
function compoundFile(children, { trailer = Buffer.alloc(0) } = {}) {
    const NONE = 0xFFFFFFFF;
    const entries = [];
    const addEntry = (name, type, items) => {
        const id = entries.length;
        const bytes = Buffer.alloc(128);
        bytes.write(name, 0, 'utf16le');
        bytes.writeUInt16LE((name.length + 1) * 2, 64);
        bytes[66] = type;
        bytes.writeUInt32LE(NONE, 68);
        bytes.writeUInt32LE(NONE, 72);
        bytes.writeUInt32LE(NONE, 76);
        entries.push(bytes);
        let previous = null;
        for (const item of items) {
            const child = typeof item === 'string' ? addEntry(item, 2, []) : addEntry(item.name, 1, item.children);
            if (previous === null) bytes.writeUInt32LE(child, 76);
            else entries[previous].writeUInt32LE(child, 72);
            previous = child;
        }
        return id;
    };
    addEntry('Root Entry', 5, children);

    const directorySectors = Math.ceil(entries.length / 4);
    const fatSector = directorySectors;
    const header = Buffer.alloc(512);
    Buffer.from([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]).copy(header);
    header.writeUInt16LE(0x3E, 0x18);
    header.writeUInt16LE(3, 0x1A);
    header.writeUInt16LE(0xFFFE, 0x1C);
    header.writeUInt16LE(9, 0x1E);
    header.writeUInt16LE(6, 0x20);
    header.writeUInt32LE(1, 0x2C);
    header.writeUInt32LE(0, 0x30);
    header.writeUInt32LE(0x1000, 0x38);
    header.writeUInt32LE(0xFFFFFFFE, 0x3C);
    header.writeUInt32LE(0xFFFFFFFE, 0x44);
    header.fill(0xFF, 0x4C);
    header.writeUInt32LE(fatSector, 0x4C);

    const fat = Buffer.alloc(512, 0xFF);
    for (let sector = 0; sector < directorySectors; sector++) {
        fat.writeUInt32LE(sector + 1 < directorySectors ? sector + 1 : 0xFFFFFFFE, sector * 4);
    }
    fat.writeUInt32LE(0xFFFFFFFD, fatSector * 4);
    const directory = Buffer.concat([...entries, Buffer.alloc(128 * (directorySectors * 4 - entries.length))]);
    return Buffer.concat([header, directory, fat, trailer]);
}

/**
 * Change the uncompressed size a ZIP archive declares for one entry, in both its local
 * file header and its central directory record, leaving the data as it is: a damaged
 * or lying size field. Assumes no ZIP64 fields, as JSZip writes small archives.
 * @param {Buffer} archive
 * @param {string} name - The entry's name
 * @param {number} size - The new declared size, at most 0xFFFFFFFF
 * @returns {Buffer} A patched copy
 */
function declareSize(archive, name, size) {
    const bytes = Buffer.from(archive);
    const target = Buffer.from(name);
    // [signature, offset of the uncompressed size, of the name length, of the name]
    const records = [[0x04034b50, 22, 26, 30], [0x02014b50, 24, 28, 46]];
    let patched = 0;
    for (let offset = 0; offset + 46 <= bytes.length; offset++) {
        for (const [signature, sizeAt, nameLengthAt, nameAt] of records) {
            if (bytes.readUInt32LE(offset) !== signature) continue;
            const nameLength = bytes.readUInt16LE(offset + nameLengthAt);
            if (nameLength !== target.length || !bytes.subarray(offset + nameAt, offset + nameAt + nameLength).equals(target)) continue;
            bytes.writeUInt32LE(size, offset + sizeAt);
            patched++;
        }
    }
    assert.equal(patched, 2, `expected a local header and a central directory record for ${name}`);
    return bytes;
}

/**
 * Run a .docx through DocxParser and UdfGenerator and unpack the resulting .udf.
 * @param {Buffer} docx
 * @returns {Promise<{parsed: Object, xml: string, doc: Document, content: string, checks: Array, udf: Buffer}>} `checks`
 *   are the editor checks (js/editor-checks.js) for the content.xml, as plain data; `udf` is the .udf file the
 *   generator made, as it would be downloaded
 */
async function convert(docx) {
    const { DocxParser, UdfGenerator, editorChecks } = loadConverter();
    const parsed = await new DocxParser().parse(docx);
    const generator = new UdfGenerator();
    const blob = await generator.generate(parsed);
    const bytes = Buffer.from(await blob.arrayBuffer());
    const udf = await JSZip.loadAsync(bytes);
    const xml = await udf.file('content.xml').async('string');
    assert.equal(generator.xml, xml, 'the generator keeps the content.xml it zipped');
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    assert.equal(doc.getElementsByTagName('parsererror').length, 0, 'content.xml must be well-formed');
    const content = doc.querySelector('template > content').textContent;
    const checks = JSON.parse(JSON.stringify(editorChecks(xml)));
    return { parsed, xml, doc, content, checks, udf: bytes };
}

/**
 * Convert a document body and check every element's offsets stay inside the content.
 * @param {string} bodyXml
 * @param {Object} [options] - See buildDocx
 */
async function convertBody(bodyXml, options) {
    const result = await convert(await buildDocx(bodyXml, options));
    assertOffsetsInBounds(result);
    return result;
}

/**
 * Every startOffset + length must fall within the CDATA content length.
 */
function assertOffsetsInBounds({ doc, content }) {
    for (const el of doc.querySelectorAll('elements [startOffset]')) {
        const start = Number(el.getAttribute('startOffset'));
        const length = Number(el.getAttribute('length'));
        assert.ok(Number.isInteger(start) && start >= 0, `bad startOffset on <${el.localName}>`);
        assert.ok(Number.isInteger(length) && length >= 0, `bad length on <${el.localName}>`);
        assert.ok(start + length <= content.length,
            `<${el.localName}> ${start}+${length} exceeds content length ${content.length}`);
    }
}

/**
 * Each expected piece must appear in order, and between pieces the content may only
 * hold what the generator adds itself: paragraph and cell separators, empty-paragraph
 * placeholders, tabs and the footnote separator line. So nothing is lost, nothing is
 * repeated and nothing is reordered.
 */
function assertTextInOrder(content, pieces) {
    const gap = /^[\s​─]*$/;
    let cursor = 0;
    for (const piece of pieces) {
        assert.ok(piece.trim(), 'expected pieces must not be blank');
        const at = content.indexOf(piece, cursor);
        assert.ok(at >= 0, `${JSON.stringify(piece)} is missing after offset ${cursor}`);
        assert.match(content.slice(cursor, at), gap,
            `unexpected content before ${JSON.stringify(piece)}: ${JSON.stringify(content.slice(cursor, at))}`);
        cursor = at + piece.length;
    }
    assert.match(content.slice(cursor), gap, `unexpected trailing content: ${JSON.stringify(content.slice(cursor))}`);
}

/**
 * Text covered by an element's startOffset/length.
 */
function textOf(el, content) {
    const start = Number(el.getAttribute('startOffset'));
    return content.slice(start, start + Number(el.getAttribute('length')));
}

/**
 * A parse's findings as plain data in this realm, without their located occurrences: the code,
 * count and examples of each, for the tests that check those
 * @param {Array<Object>} findings - parse().findings
 * @returns {Array<{code: string, count: number, examples: Array<string>}>}
 */
function findingSummaries(findings) {
    return JSON.parse(JSON.stringify(findings)).map(({ occurrences, ...summary }) => summary);
}

module.exports = { loadConverter, buildDocx, compoundFile, declareSize, convert, convertBody, assertOffsetsInBounds, assertTextInOrder, textOf, findingSummaries };
